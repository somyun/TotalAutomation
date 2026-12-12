class ConfigManager {
    static ConfigPath := A_ScriptDir "\config.json"
    static Config := Map()
    static CurrentUser := Map() ; 현재 로그인한 유저의 '프로필' 객체 (user.profile)
    static NeedsPasswordReset := false ; 복호화 실패로 인한 암호 초기화 발생 플래그

    ; 설정 로드
    static Load() {
        if !FileExist(this.ConfigPath) {
            this.Config := Map("users", Map(), "appSettings", Map())
            this.Save() ; 즉시 파일 생성
            return true
        }

        try {
            fileContent := FileRead(this.ConfigPath, "UTF-8")
            this.Config := JSON.parse(fileContent)

            ; 플래그 초기화
            this.NeedsPasswordReset := false
            hasDecryptionError := false

            ; 민감한 필드 복호화
            key := this.GetKey()
            needsMigration := false
            if this.Config.Has("users") {
                for uid, user in this.Config["users"] {
                    if user.Has("profile") {
                        ; _DecryptProfile이 실패(false)를 반환하면 에러 플래그 설정
                        if !this._DecryptProfile(user["profile"], key, &needsMigration) {
                            hasDecryptionError := true
                        }
                    }
                }
            }

            ; 구 형식(ENC_)·저장된 2차 비밀번호는 새 형식으로 바로 다시 저장한다.
            if (needsMigration && !hasDecryptionError)
                this.Save()

            ; 복호화 오류가 하나라도 있었다면
            if (hasDecryptionError) {
                this.NeedsPasswordReset := true
                this.Save() ; 빈 암호를 파일에 즉시 저장
            }

            return true

        } catch as e {
            MsgBox("설정 파일 로드 중 오류 발생: " e.Message, "오류", "Iconx")
            return false
        }
    }

    ; 설정 저장
    static Save() {
        try {
            ; 1. 파일이 존재하는지 확인 (파일 ID를 얻기 위해)
            if !FileExist(this.ConfigPath)
                FileAppend("", this.ConfigPath, "UTF-8")

            ; 2. 저장할 데이터 준비 (민감한 필드 암호화)
            key := this.GetKey()

            ; 메모리 내 구성을 수정하지 않도록 JSON을 통한 깊은 복사
            configToSave := JSON.parse(JSON.stringify(this.Config))

            if (key != "" && configToSave.Has("users")) {
                for uid, user in configToSave["users"] {
                    if user.Has("profile") {
                        this._EncryptProfile(user["profile"], key)
                    }
                }
            }

            fileContent := JSON.stringify(configToSave, 4)

            ; 3. 파일 덮어쓰기 (FileOpen을 "w"로 사용하여 파일 ID 보존)
            fObj := FileOpen(this.ConfigPath, "w", "UTF-8")
            fObj.Write(fileContent)
            fObj.Close()

            return true
        } catch as e {
            MsgBox("설정 파일 저장 중 오류 발생: " e.Message, "오류", "Iconx")
            return false
        }
    }

    ; 전역 설정 가져오기 (appSettings 등)
    static Get(keyPath, defaultValue := "") {
        return this._GetValue(this.Config, keyPath, defaultValue)
    }

    ; 전역 설정 설정하기
    static Set(keyPath, value) {
        this._SetValue(this.Config, keyPath, value)
        this.Save()
    }

    ; --- 사용자별 설정 메서드 ---

    ; 현재 로그인한 유저의 ID 가져오기
    static GetCurrentUserID() {
        if this.CurrentUser.Has("id")
            return this.CurrentUser["id"]
        return ""
    }

    ; 특정 유저의 루트 객체 가져오기
    static GetUserRoot(userID) {
        if !this.Config.Has("users")
            this.Config["users"] := Map()

        if !this.Config["users"].Has(userID)
            this._InitializeUser(userID)

        return this.Config["users"][userID]
    }

    ; 현재 유저의 설정 가져오기 (예: "hotkeys", "presets.dailyLog")
    static GetUserConfig(keyPath, defaultValue := "") {
        uid := this.GetCurrentUserID()
        if (uid == "")
            return defaultValue
        userRoot := this.GetUserRoot(uid)
        return this._GetValue(userRoot, keyPath, defaultValue)
    }

    ; 현재 유저의 설정 저장하기
    static SetUserConfig(keyPath, value) {
        uid := this.GetCurrentUserID()
        if (uid == "")
            return
        userRoot := this.GetUserRoot(uid)
        this._SetValue(userRoot, keyPath, value)
        this.Save()
    }

    ; 유저 초기화 (기본 구조 생성)
    static _InitializeUser(userID) {
        this.Config["users"][userID] := Map(
            "profile", Map("id", userID),
            "hotkeys", [],
            "presets", Map()
        )
    }

    ; 프로필 목록 가져오기 (로그인 화면용 - 비밀번호를 뺀 profile 사본 리스트 반환)
    static GetProfiles() {
        profiles := []
        if this.Config.Has("users") {
            for uid, data in this.Config["users"] {
                if data.Has("profile")
                    profiles.Push(this.UiProfile(data["profile"]))
            }
        }
        return profiles
    }

    ; 내부 헬퍼: Get Value
    static _GetValue(rootObj, keyPath, defaultValue) {
        keys := StrSplit(keyPath, ".")
        current := rootObj

        for k in keys {
            if !IsObject(current) || !current.Has(k)
                return defaultValue
            current := current[k]
        }
        return current
    }

    ; 내부 헬퍼: Set Value
    static _SetValue(rootObj, keyPath, value) {
        keys := StrSplit(keyPath, ".")
        current := rootObj

        loop keys.Length - 1 {
            k := keys[A_Index]
            if !current.Has(k)
                current[k] := Map()
            current := current[k]
        }

        lastKey := keys[keys.Length]
        current[lastKey] := value
    }

    static GetKey() {
        if FileExist(this.ConfigPath)
            return GetFileID(this.ConfigPath)
        return ""
    }

    ; 저장하는 비밀번호는 통합(1차)·SAP 두 가지뿐이다. 2차 비밀번호는 저장하지 않고
    ; 실행 중에만 SecretStore(메모리 암호화)에 둔다.
    static SecretFields := ["webPW", "sapPW"]

    ; 디스크에는 현재 Windows 사용자 DPAPI 암호문("DPAPI_")으로 저장한다.
    static _EncryptProfile(profile, key) {
        if profile.Has("pw2")
            profile.Delete("pw2")
        for field in this.SecretFields {
            if profile.Has(field) && profile[field] != "" {
                value := profile[field]
                if (SubStr(value, 1, 6) = "DPAPI_" || SubStr(value, 1, 4) = "ENC_")
                    continue ; 이중 암호화 방지
                encrypted := SessionStore.DpapiProtect("_OK_" value)
                profile[field] := "DPAPI_" EdgeBridge.Base64Encode(encrypted, encrypted.Size)
            }
        }
    }

    ; DPAPI_(현재 형식)와 ENC_(구 형식: config.json 파일 ID 키 AES)를 모두 읽는다.
    ; 구 형식이나 저장된 2차 비밀번호가 있으면 needsMigration을 켜서 새 형식으로 다시 저장하게 한다.
    static _DecryptProfile(profile, key, &needsMigration := false) {
        allSuccess := true
        if profile.Has("pw2") {
            profile.Delete("pw2")
            needsMigration := true
        }
        for field in this.SecretFields {
            if !profile.Has(field) || profile[field] = ""
                continue
            value := profile[field]
            try {
                if (SubStr(value, 1, 6) = "DPAPI_") {
                    decryptedRaw := SessionStore.DpapiUnprotect(EdgeBridge.Base64Decode(SubStr(value, 7)))
                } else if (SubStr(value, 1, 4) = "ENC_") {
                    if (key = "")
                        throw Error("No legacy key")
                    decryptedRaw := Decrypt(SubStr(value, 5), key)
                    needsMigration := true
                } else {
                    continue ; 평문(구버전) 값은 그대로 두고 저장 시 암호화한다.
                }
                if (SubStr(decryptedRaw, 1, 4) != "_OK_")
                    throw Error("Decryption Validation Failed")
                profile[field] := SubStr(decryptedRaw, 5)
            } catch {
                profile[field] := ""
                allSuccess := false
            }
        }
        return allSuccess
    }

    ; UI로 보내는 사용자 프로필: 비밀번호는 빼고 저장 여부만 알린다.
    static UiProfile(profile) {
        result := Map()
        if !(profile is Map)
            return result
        for name, value in profile {
            if (name = "webPW" || name = "sapPW" || name = "pw2")
                continue
            result[name] := value
        }
        result["hasWebPW"] := profile.Has("webPW") && profile["webPW"] != "" ? JSON.true : JSON.false
        result["hasSapPW"] := profile.Has("sapPW") && profile["sapPW"] != "" ? JSON.true : JSON.false
        return result
    }

    ; UI로 보내는 설정 전체 사본(비밀번호 제외).
    static ForUi() {
        copy := JSON.parse(JSON.stringify(this.Config))
        if copy.Has("users") {
            for uid, user in copy["users"] {
                if (user is Map) && user.Has("profile")
                    user["profile"] := this.UiProfile(user["profile"])
            }
        }
        return copy
    }

    ; UI가 보낸 설정으로 교체할 때 비밀번호는 UI 값이 아니라 기존 값을 유지한다.
    ; 비밀번호는 로그인·SAP 확인 단계에서 맞는 값이 확인될 때만 SetUserSecret으로 바뀐다.
    static ReplaceFromUi(newConfig) {
        if !(newConfig is Map)
            return
        if newConfig.Has("users") {
            for uid, user in newConfig["users"] {
                if !(user is Map) || !user.Has("profile") || !(user["profile"] is Map)
                    continue
                profile := user["profile"]
                for name in ["webPW", "sapPW", "pw2", "hasWebPW", "hasSapPW"] {
                    if profile.Has(name)
                        profile.Delete(name)
                }
                if this.Config.Has("users") && this.Config["users"].Has(uid) {
                    oldProfile := this.Config["users"][uid].Get("profile", Map())
                    for field in this.SecretFields {
                        if oldProfile.Has(field)
                            profile[field] := oldProfile[field]
                    }
                }
            }
        }
        this.Config := newConfig
    }

    static SetUserSecret(userID, field, value) {
        if !this._SecretIndex(field)
            throw Error("저장할 수 없는 비밀번호 항목입니다.")
        profile := this.GetUserRoot(userID)["profile"]
        profile[field] := value
        if (this.GetCurrentUserID() = userID && IsObject(this.CurrentUser))
            this.CurrentUser[field] := value
        this.Save()
    }

    static _SecretIndex(field) {
        for index, name in this.SecretFields {
            if (name = field)
                return index
        }
        return 0
    }

    ; JSONBin.io 클라우드 저장
    static ReadJson() {
        global ConfigBinId, ConfigApiKey
        http := ComObject("WinHttp.WinHttpRequest.5.1")
        http.Open("GET", "https://api.jsonbin.io/v3/b/" . ConfigBinId . "/latest", false)
        http.SetRequestHeader("X-Access-Key", ConfigApiKey)
        http.SetRequestHeader("X-Bin-Meta", "false")  ; 메타데이터 제외, 순수 JSON만 반환
        http.Send()
        return http.ResponseText
    }

    ; ====== JSON 쓰기 ======
    static WriteJson(JsonData) {
        global ConfigBinId, ConfigApiKey
        http := ComObject("WinHttp.WinHttpRequest.5.1")
        http.Open("PUT", "https://api.jsonbin.io/v3/b/" . ConfigBinId, false)
        http.SetRequestHeader("Content-Type", "application/json")
        http.SetRequestHeader("X-Access-Key", ConfigApiKey)
        http.Send(JsonData)
        return http.ResponseText
    }

}
