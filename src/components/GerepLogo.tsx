import React, { useState } from 'react';

interface GerepLogoProps {
  compact?: boolean;
}

export const GEREP_LOGO_SRC = '/assets/aistudio/image_0f156d61.png';

export const GerepLogo: React.FC<GerepLogoProps> = ({ compact = false }) => {
  const [imgError, setImgError] = useState(false);

  if (imgError) {
    return (
      <div className="inline-flex items-center gap-2 select-none">
        <div className="font-display text-base font-extrabold tracking-tight text-[#004890]">GEREP</div>
        <div className="text-[11px] font-bold tracking-wider text-[#0A5C2B] uppercase">Environnement</div>
      </div>
    );
  }

  return (
    <div
      className={`inline-flex items-center justify-center bg-white overflow-hidden shrink-0 select-none ${
        compact ? 'w-36 h-10 rounded-md' : 'w-44 h-12 rounded-lg'
      }`}
    >
      <img
        src={GEREP_LOGO_SRC}
        alt="GEREP Environnement"
        referrerPolicy="no-referrer"
        onError={() => setImgError(true)}
        className="w-full h-full object-cover object-[50%_45%]"
      />
    </div>
  );
};
