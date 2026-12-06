import { initialsFromLabel } from "@better-teams/core/chat";
import type { CSSProperties } from "react";

type AvatarFallbackPresentation = {
  initials: string;
  style: CSSProperties;
};

function seedFromInitials(initials: string): number {
  return Array.from(initials).reduce(
    (seed, char) => seed * 37 + char.charCodeAt(0),
    17,
  );
}

export function avatarFallbackPresentation(
  label: string,
): AvatarFallbackPresentation {
  const initials = initialsFromLabel(label);
  const hue = (seedFromInitials(initials) * 29) % 360;

  return {
    initials,
    style: {
      backgroundColor: `oklch(0.5 0.11 ${hue})`,
      color: "white",
    },
  };
}
