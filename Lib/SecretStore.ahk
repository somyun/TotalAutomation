#Requires AutoHotkey v2.0

; ==============================================================================
; SecretStore
; 실행 중에만 쓰는 비밀값(2차 비밀번호 등)을 CryptProtectMemory로 암호화해 메모리에 보관한다.
; 디스크·로그·UI로 내보내지 않는다. 매크로 후 Reload 할 때만 DPAPI 암호문을
; 환경 변수로 새 프로세스에 넘기고, 새 프로세스는 읽자마자 지운다.
; ==============================================================================
class SecretStore {
    static Items := Map()
    static HandOffVariable := "TA_SECRET_HANDOFF"
    static BlockSize := 16 ; CRYPTPROTECTMEMORY_BLOCK_SIZE

    static Set(name, value) {
        value := String(value)
        if (value = "") {
            this.Delete(name)
            return
        }
        chars := StrLen(value) + 1
        size := Ceil(chars * 2 / this.BlockSize) * this.BlockSize
        protected := Buffer(size, 0)
        StrPut(value, protected, "UTF-16")
        if !DllCall("Crypt32.dll\CryptProtectMemory", "Ptr", protected.Ptr, "UInt", size, "UInt", 0, "Int")
            throw OSError(A_LastError, "메모리 암호화 실패")
        this.Delete(name)
        this.Items[name] := protected
    }

    static Get(name) {
        if !this.Items.Has(name)
            return ""
        protected := this.Items[name]
        clear := Buffer(protected.Size, 0)
        DllCall("Kernel32.dll\RtlMoveMemory", "Ptr", clear.Ptr, "Ptr", protected.Ptr, "UPtr", protected.Size)
        try {
            if !DllCall("Crypt32.dll\CryptUnprotectMemory", "Ptr", clear.Ptr, "UInt", clear.Size, "UInt", 0, "Int")
                throw OSError(A_LastError, "메모리 복호화 실패")
            return StrGet(clear, "UTF-16")
        } finally {
            DllCall("Kernel32.dll\RtlZeroMemory", "Ptr", clear.Ptr, "UPtr", clear.Size)
        }
    }

    static Has(name) => this.Items.Has(name)

    static Delete(name) {
        if this.Items.Has(name) {
            protected := this.Items[name]
            DllCall("Kernel32.dll\RtlZeroMemory", "Ptr", protected.Ptr, "UPtr", protected.Size)
            this.Items.Delete(name)
        }
    }

    static Clear() {
        for name in [this.Items*]
            this.Delete(name)
    }

    ; Reload 직전에 호출한다. 현재 Windows 사용자만 복호화할 수 있는 DPAPI 암호문으로 넘긴다.
    static HandOffForReload() {
        if !this.Items.Count
            return
        values := Map()
        for name in this.Items
            values[name] := this.Get(name)
        try {
            encrypted := SessionStore.DpapiProtect(JSON.stringify(values))
            EnvSet(this.HandOffVariable, EdgeBridge.Base64Encode(encrypted, encrypted.Size))
        } finally {
            for name in values
                values[name] := ""
        }
    }

    ; 시작 시 호출한다. 넘겨받은 값이 있으면 메모리 보관소로 옮기고 환경 변수를 지운다.
    static RestoreAfterReload() {
        handOff := EnvGet(this.HandOffVariable)
        if (handOff = "")
            return false
        EnvSet(this.HandOffVariable) ; 자식 프로세스로 전달되지 않도록 즉시 제거
        try {
            values := JSON.parse(SessionStore.DpapiUnprotect(EdgeBridge.Base64Decode(handOff)))
            for name, value in values
                this.Set(name, value)
            return true
        } catch {
            return false
        }
    }
}
