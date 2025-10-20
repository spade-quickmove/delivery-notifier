
import React from 'react'
type Props = { checked: boolean, onCheckedChange: (v:boolean)=>void, id?: string }
export function Switch({ checked, onCheckedChange, id }: Props) {
  return (
    <button id={id} aria-pressed={checked}
      onClick={()=>onCheckedChange(!checked)}
      className={`h-6 w-11 rounded-full transition-colors ${checked?'bg-slate-900':'bg-slate-300'} relative`}>
      <span className={`absolute top-0.5 h-5 w-5 rounded-full bg-white transition-transform ${checked?'translate-x-6':'translate-x-1'}`}/>
    </button>
  )
}
