
import React from 'react'
type Props = React.ButtonHTMLAttributes<HTMLButtonElement> & { variant?: 'default'|'outline'|'destructive', size?: 'sm'|'md' }
export function Button({ className='', variant='default', size='md', ...props }: Props) {
  const v = variant==='outline' ? 'border border-slate-300 bg-white text-slate-700 hover:bg-slate-50' :
            variant==='destructive' ? 'bg-red-600 text-white hover:bg-red-700' :
            'bg-slate-900 text-white hover:bg-slate-800'
  const s = size==='sm' ? 'px-3 py-1.5 text-sm rounded-md' : 'px-4 py-2 rounded-lg'
  return <button className={`${v} ${s} ${className}`} {...props} />
}
