'use client'

import { useEffect, useState } from 'react'
import StaffingApp, { type Workspace } from './StaffingApp'

// Shown every time the app opens: pick Code Pod (the original app, unchanged) or GenAI Core.
export default function WorkspaceGate() {
  const [ws, setWs] = useState<Workspace | null>(null)

  // Theme: the app normally sets this; mirror the saved choice so the picker matches it.
  useEffect(() => {
    const saved = localStorage.getItem('theme')
    const light = saved === 'light' || ((!saved || saved === 'system') && window.matchMedia('(prefers-color-scheme: light)').matches)
    document.documentElement.classList.toggle('light', light)
  }, [])

  // Palette + tab title follow the workspace
  useEffect(() => {
    document.documentElement.classList.toggle('genai', ws === 'genai')
    document.title = ws === 'genai' ? 'GenAI Core Project Manager' : 'Code Pod Project Manager'
  }, [ws])

  if (ws) return <StaffingApp key={ws} workspace={ws} onSwitchWorkspace={() => setWs(null)} />

  const card = (key: Workspace, title: string, logo: React.ReactNode, sub: string) => (
    <button
      onClick={() => setWs(key)}
      className="group flex flex-col items-center gap-5 w-full sm:w-72 rounded-2xl border border-gray-800 bg-gray-900 px-8 py-10 transition-all hover:-translate-y-0.5 hover:border-gray-600 hover:shadow-xl focus:outline-none focus-visible:ring-2 focus-visible:ring-gray-500"
    >
      <div className="h-28 flex items-center justify-center">{logo}</div>
      <div className="text-center">
        <p className="text-lg font-semibold text-gray-100">{title}</p>
        <p className="text-xs text-gray-500 mt-1">{sub}</p>
      </div>
    </button>
  )

  return (
    <div className="min-h-screen bg-gray-950 text-gray-100 flex flex-col items-center justify-center px-4 py-12">
      <p className="text-xs uppercase tracking-[0.2em] text-gray-500 mb-8">Choose a workspace</p>
      <div className="flex flex-col sm:flex-row gap-5 w-full sm:w-auto">
        {card(
          'codepod',
          'Code Pod',
          // eslint-disable-next-line @next/next/no-img-element
          <img src="/logo.png" alt="" className="h-28 w-auto select-none" />,
          'Project manager',
        )}
        {card(
          'genai',
          'GenAI Core',
          <>
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img src="/genai-mark.png" alt="" className="h-24 w-auto select-none genai-logo-light" />
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img src="/genai-mark-white.png" alt="" className="h-24 w-auto select-none genai-logo-dark" />
          </>,
          'Pods, projects & staffing',
        )}
      </div>
    </div>
  )
}
