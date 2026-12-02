using System;

namespace Impulse.Services.Common
{
    /// <summary>
    /// Circuit-scoped event bus for header widget actions (Sticky Notes, AI Chatbot).
    /// Must remain Scoped (never static/Singleton) so actions stay isolated to the current user's browser tab.
    /// </summary>
    public class WidgetStateService
    {
        public event Action? OnAddStickyNote;
        public event Action? OnToggleAiChatbot;

        public void TriggerAddStickyNote() => OnAddStickyNote?.Invoke();
        public void TriggerToggleAiChatbot() => OnToggleAiChatbot?.Invoke();
    }
}
