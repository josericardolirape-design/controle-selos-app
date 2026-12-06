import { useEffect, useState } from "react";

/**
 * Retorna true para visualização PC/Desktop (>= minWidthPx, padrão 768px = breakpoint `md` do Tailwind)
 * e false para visualização Celular (< minWidthPx).
 */
export function useIsDesktop(minWidthPx = 768): boolean {
  const [isDesktop, setIsDesktop] = useState<boolean>(() => {
    if (typeof window === "undefined" || typeof window.matchMedia !== "function") {
      return true;
    }
    return window.matchMedia(`(min-width: ${minWidthPx}px)`).matches;
  });

  useEffect(() => {
    if (typeof window === "undefined" || typeof window.matchMedia !== "function") {
      return;
    }

    const mediaQuery = window.matchMedia(`(min-width: ${minWidthPx}px)`);
    const update = () => setIsDesktop(mediaQuery.matches);
    update();

    if (typeof mediaQuery.addEventListener === "function") {
      mediaQuery.addEventListener("change", update);
      return () => mediaQuery.removeEventListener("change", update);
    }

    mediaQuery.addListener(update);
    return () => mediaQuery.removeListener(update);
  }, [minWidthPx]);

  return isDesktop;
}
