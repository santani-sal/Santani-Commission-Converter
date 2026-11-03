import React from 'react';

export default function AnimeMascot({ small = false, className = '' }) {
  return (
    <div className={`mascot ${small ? 'mascot-small' : ''} ${className}`} aria-hidden="true">
      <span className="mascot-spark mascot-spark-a">✦</span>
      <span className="mascot-spark mascot-spark-b">✿</span>
      <img src={`${import.meta.env.BASE_URL}anime-mascot.png`} alt="" />
      <span className="mascot-shadow" />
    </div>
  );
}
