// File: src/components/SignatureCanvas.tsx
import {
  useEffect,
  useRef,
  useState,
  forwardRef,
  useImperativeHandle,
  type ForwardRefRenderFunction,
} from "react";

export type SignatureCanvasHandle = {
  clear: () => void;
  getDataUrl: () => string | null;
};

type Props = {
  onChange?: (dataUrl: string | null) => void;
  height?: number;
};

const SignatureCanvasImpl: ForwardRefRenderFunction<SignatureCanvasHandle, Props> = (
  { onChange, height = 160 },
  ref
) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [drawing, setDrawing] = useState(false);
  const [paths, setPaths] = useState<Array<Array<{ x: number; y: number }>>>([]);

  useImperativeHandle(ref, () => ({
    clear() {
      setPaths([]);
      if (onChange) onChange(null);
      const c = canvasRef.current;
      if (c) {
        const ctx = c.getContext("2d")!;
        ctx.clearRect(0, 0, c.width, c.height);
      }
    },
    getDataUrl() {
      const c = canvasRef.current;
      return c ? c.toDataURL("image/png") : null;
    },
  }));

  useEffect(() => {
    redraw();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [paths]);

  function getPos(e: PointerEvent | React.PointerEvent<HTMLCanvasElement>) {
    const c = canvasRef.current!;
    const rect = c.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  }

  function start(e: React.PointerEvent<HTMLCanvasElement>) {
    if (!canvasRef.current) return;
    canvasRef.current.setPointerCapture(e.pointerId);
    setDrawing(true);
    const p = getPos(e);
    setPaths((prev) => [...prev, [p]]);
  }

  function move(e: React.PointerEvent<HTMLCanvasElement>) {
    if (!drawing) return;
    const p = getPos(e);
    setPaths((prev) => {
      const copy = prev.map((seg) => [...seg]);
      copy[copy.length - 1].push(p);
      return copy;
    });
  }

  function end(e: React.PointerEvent<HTMLCanvasElement>) {
    if (!canvasRef.current) return;
    canvasRef.current.releasePointerCapture(e.pointerId);
    setDrawing(false);
    exportPng();
  }

  function undo() {
    setPaths((prev) => {
      const next = [...prev];
      next.pop();
      return next;
    });
    exportPng(true);
  }

  function redraw() {
    const c = canvasRef.current;
    if (!c) return;
    const ctx = c.getContext("2d")!;
    ctx.clearRect(0, 0, c.width, c.height);
    ctx.lineWidth = 2;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.strokeStyle = "#0f172a"; // slate-900
    for (const seg of paths) {
      if (seg.length < 2) continue;
      ctx.beginPath();
      ctx.moveTo(seg[0].x, seg[0].y);
      for (let i = 1; i < seg.length; i++) ctx.lineTo(seg[i].x, seg[i].y);
      ctx.stroke();
    }
  }

  function exportPng(skipChange?: boolean) {
    const c = canvasRef.current;
    if (!c) return;
    const dataUrl = c.toDataURL("image/png");
    if (!skipChange && onChange) onChange(dataUrl);
  }

  function clearAll() {
    if (ref && typeof ref !== "function") {
      ref.current?.clear();
    } else {
      setPaths([]);
      onChange?.(null);
    }
  }

  return (
    <div className="grid gap-2">
      <div className="rounded-xl border bg-white">
        <canvas
          ref={canvasRef}
          width={800}
          height={height}
          className="w-full block rounded-xl"
          onPointerDown={start}
          onPointerMove={move}
          onPointerUp={end}
          onPointerLeave={end}
        />
      </div>
      <div className="flex gap-2">
        <button type="button" className="px-3 py-2 rounded-xl border" onClick={undo}>
          Undo
        </button>
        <button type="button" className="px-3 py-2 rounded-xl border" onClick={clearAll}>
          Clear
        </button>
      </div>
    </div>
  );
};

const SignatureCanvas = forwardRef(SignatureCanvasImpl);
export default SignatureCanvas;
