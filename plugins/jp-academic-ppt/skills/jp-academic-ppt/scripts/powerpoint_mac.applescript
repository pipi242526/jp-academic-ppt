-- Operate only on the uniquely named temporary deck opened by slideshow.py.
on run argv
    set mode to item 1 of argv
    set deckName to item 2 of argv
    tell application "Microsoft PowerPoint"
        if mode is "check" then
            if (count of slide show windows) is not 0 then error "A slide show is already open"
            return version
        else if mode is "start" then
            if (count of slide show windows) is not 0 then error "A slide show is already open"
            repeat 80 times
                if exists presentation deckName then exit repeat
                delay 0.1
            end repeat
            set cfg to slide show settings of presentation deckName
            set show type of cfg to slide show type window
            set advance mode of cfg to slide show advance manual advance
            set range type of cfg to slide show range show all
            set show with presenter of cfg to false
            set loop until stopped of cfg to false
            run slide show cfg
            delay 1
        else if mode is "close" then
            if (count of slide show windows) is 1 then
                if name of presentation of slide show window 1 is deckName then exit slide show slideshow view of slide show window 1
            end if
            delay 0.3
            if exists presentation deckName then close presentation deckName saving no
            return
        end if
        if (count of slide show windows) is not 1 then error "Expected one show"
        set sw to slide show window 1
        if name of presentation of sw is not deckName then error "Unexpected presentation"
        if mode is "advance" then
            go to next slide slideshow view of sw
            delay 0.8
        end if
        return slide index of slide of slideshow view of sw
    end tell
end run
