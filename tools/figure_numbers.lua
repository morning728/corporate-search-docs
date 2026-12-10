-- Номера подписанных рисунков и ссылок в порядке документа.
-- Word получает поля SEQ/REF с готовыми значениями даже без запуска Word.

local function word_field(instruction, number)
  return '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' ..
    '<w:r><w:instrText xml:space="preserve"> ' .. instruction .. ' </w:instrText></w:r>' ..
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' ..
    '<w:r><w:t>' .. number .. '</w:t></w:r>' ..
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
end

function Pandoc(document)
  local figures = {}
  local count = 0
  local is_word = FORMAT == 'docx'

  document = document:walk({Figure = function(figure)
    count = count + 1
    local bookmark = 'FigureNumber_' .. count
    local bookmark_id = 1000000 + count
    if figure.identifier ~= '' then
      if figures[figure.identifier] then
        error('Повторяется идентификатор рисунка: ' .. figure.identifier)
      end
      figures[figure.identifier] = {number = count, bookmark = bookmark}
    end

    local caption = figure.caption
    local blocks = caption.long
    if not blocks[1] or (blocks[1].t ~= 'Plain' and blocks[1].t ~= 'Para') then
      error('Для рисунка нужна текстовая подпись: ' .. figure.identifier)
    end
    local number = pandoc.Str(tostring(count))
    if is_word then
      number = pandoc.RawInline('openxml',
        '<w:bookmarkStart w:id="' .. bookmark_id .. '" w:name="' .. bookmark .. '"/>' ..
        word_field([[SEQ Figure \* ARABIC]], count) ..
        '<w:bookmarkEnd w:id="' .. bookmark_id .. '"/>')
    end
    local prefix = pandoc.Inlines({pandoc.Str('Рисунок'), pandoc.Space(), number,
      pandoc.Space(), pandoc.Str('—'), pandoc.Space()})
    prefix:extend(blocks[1].content)
    blocks[1].content = prefix
    caption.long = blocks
    figure.caption = caption
    return figure
  end})

  -- Отдельный проход позволяет ссылаться на рисунок до его появления в тексте.
  document = document:walk({Link = function(link)
    if link.target:sub(1, 5) ~= '#fig:' then
      return nil
    end
    local figure = figures[link.target:sub(2)]
    if not figure then
      error('Не найден рисунок для ссылки: ' .. link.target)
    end
    link.content:insert(pandoc.Space())
    link.content:insert(is_word and pandoc.RawInline('openxml',
      word_field('REF ' .. figure.bookmark, figure.number)) or
      pandoc.Str(tostring(figure.number)))
    return link
  end})
  return document
end
