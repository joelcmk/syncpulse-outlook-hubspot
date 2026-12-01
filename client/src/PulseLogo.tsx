type PulseLogoProps = {
  size?: number;
  className?: string;
};

export default function PulseLogo({ size = 32, className }: PulseLogoProps) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 64 64"
      fill="none"
      aria-hidden="true"
      className={className}
    >
      <g stroke="#ffffff" strokeLinecap="round" strokeLinejoin="round">
        <path
          d="M19.5 15.2 H44.5 Q53.5 15.2 53.5 24.2 V46.8 Q53.5 55.8 44.5 55.8 H19.5 Q10.5 55.8 10.5 46.8 V24.2 Q10.5 15.2 19.5 15.2 Z"
          strokeWidth="3.5"
        />
        <path
          d="M20.1 39.7 H29.6 L31.4 25.4 L33.2 44.5 L35 39.7 H43.9"
          strokeWidth="3.5"
        />
        <path d="M29.65 25.4 L33.15 25.4 L31.4 21.15 Z" fill="#ffffff" stroke="none" />
        <path d="M23 6.1 V16.3 M41 6.1 V16.3" strokeWidth="4.3" />
      </g>
    </svg>
  );
}
