import type { Transition, Variants } from 'framer-motion';

export const EDITORIAL_SPRING: Transition = {
  type: 'spring',
  stiffness: 340,
  damping: 28,
  mass: 0.9,
};

export const SNAPPY_TRANSITION: Transition = {
  duration: 0.22,
  ease: [0.22, 1, 0.36, 1],
};

export const TACTILE_TAP = {
  scale: 0.97,
};

export const CARD_HOVER = {
  y: -2,
  transition: EDITORIAL_SPRING,
};

export const staggerContainer: Variants = {
  hidden: { opacity: 0 },
  visible: {
    opacity: 1,
    transition: {
      staggerChildren: 0.055,
      delayChildren: 0.03,
    },
  },
};

export const editorialItem: Variants = {
  hidden: { opacity: 0, y: 10 },
  visible: {
    opacity: 1,
    y: 0,
    transition: EDITORIAL_SPRING,
  },
};

export const sheetSlide: Variants = {
  hidden: { opacity: 0, y: 20, scale: 0.98 },
  visible: {
    opacity: 1,
    y: 0,
    scale: 1,
    transition: EDITORIAL_SPRING,
  },
  exit: {
    opacity: 0,
    y: 16,
    scale: 0.98,
    transition: { duration: 0.16 },
  },
};
