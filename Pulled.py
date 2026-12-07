import wx
import wx.grid			as gridlib
import re
import os
import unicodedata
from collections import defaultdict

import Utils
import Model
from ReorderableGrid 	import ReorderableGrid
from ReadSignOnSheet	import ExcelLink
from FixCategories import FixCategories, SetCategory
from GetResults			import GetResults, getPulledCmpTuple
from RaceInputState import RaceInputState

def getRiderInfo( bib ):
	race = Model.race
	try:
		riderInfo = race.excelLink.read()[bib]
	except (KeyError, AttributeError):
		return '', '', ''
	
	CatComponent = Model.Category.CatComponent
	for cat in race.getCategories( startWaveOnly=False ):
		if cat.catType == CatComponent and cat.matches(bib):
			componentName = cat.fullname
			break
	else:
		componentName = ''
	
	return ', '.join( f for f in (riderInfo.get('LastName',''), riderInfo.get('FirstName','')) if f ), riderInfo.get('Team', ''), componentName

def parsePulledPaste( text ):
	'''
		Parse rows copied from a spreadsheet (or typed text) into a list of (lapsToGo, bib).
		The columns match the table: Laps to Go on the left, Bib on the right.
		A single column is taken as the Bib.
		lapsToGo is 0 when blank, which means "same as the row above".
		Rows without a numeric Bib (eg. a header row) are skipped.
	'''
	def toInt( v ):
		# Accepts "6", "6.0", "-6" and "6 laps".  Returns None if there is no number.
		m = re.match( r'[-+]?\s*(\d+)(?:\.0*)?(?!\d)', v.strip() )
		return int(m.group(1)) if m else None
	
	# Normalizes full-width digits and spaces.
	text = unicodedata.normalize( 'NFKC', text or '' )
	rows = []
	for line in text.splitlines():
		if not line.strip():
			continue
		if '\t' in line:
			fields = line.split( '\t' )		# Spreadsheet columns - keep empty cells.
		else:
			fields = re.split( r'[,;\s]+', line.rstrip() )
		if len(fields) == 1:
			lapsToGo, bib = None, toInt( fields[0] )
		else:
			lapsToGo, bib = toInt( fields[0] ), toInt( fields[1] )
		if not bib:
			continue
		rows.append( (lapsToGo or 0, bib) )
	return rows

class TimeEditor(gridlib.GridCellEditor):
	defaultValue = '00:00.000'

	def __init__(self):
		self._tc = None
		self.startValue = self.defaultValue
		super().__init__()
		
	def Create( self, parent, id = wx.ID_ANY, evtHandler = None ):
		self._tc = wx.TextCtrl( parent, id, value=self.defaultValue )
		self.SetControl( self._tc )
		if evtHandler:
			self._tc.PushEventHandler( evtHandler )
	
	def SetSize( self, rect ):
		self._tc.SetSize(rect.x, rect.y, rect.width+2, rect.height+2, wx.SIZE_ALLOW_MINUS_ONE )
	
	def BeginEdit( self, row, col, grid ):
		self.startValue = grid.GetTable().GetValue(row, col)
		self._tc.SetValue( self.startValue )
		self._tc.SetFocus()
		
	def EndEdit( self, row, col, grid, value = None ):
		val = self._tc.GetValue()
		val = re.sub( '[^0-9.:]', '', val )
		s = 0.0
		for f in val.split(':'):
			s *= 60.0
			try:
				s += float( f )
			except Exception:
				pass
		val = Utils.formatTime( s, highPrecision=True ) if s else ''
		if val != self.startValue:
			grid.GetTable().SetValue( row, col, val )
		
	def Reset( self ):
		self._tc.SetValue( self.startValue )
		
	def Clone( self ):
		return TimeEditor()

class Pulled( wx.Panel ):
	spareRows = 20
	
	def __init__( self, parent, id=wx.ID_ANY, size=wx.DefaultSize ):
		super().__init__( parent, id, size=size )
		
		self.state = RaceInputState()
		
		vsOverall = wx.BoxSizer( wx.VERTICAL )
		
		self.hbs = wx.BoxSizer(wx.HORIZONTAL)
		self.showingCategoryLabel = wx.StaticText( self, label='{}:'.format(_('Start Wave')) )
		self.showingCategory = wx.StaticText( self )
		self.showingCategory.SetFont( self.showingCategory.GetFont().Bold() )
		self.categoryLabel = wx.StaticText( self, label=_('Category:') )
		self.categoryChoice = wx.Choice( self )
		self.Bind(wx.EVT_CHOICE, self.doChooseCategory, self.categoryChoice)
		self.useTableToPullRidersCkBox = wx.CheckBox( self, label=_('Use this Table to Pull Riders') )
		self.useTableToPullRidersCkBox.SetToolTip( wx.ToolTip(_('Also requires Laps to be set in Categories screen.')) )
		self.useTableToPullRidersCkBox.Bind( wx.EVT_CHECKBOX, self.onUseTableToPullRiders )
		self.commitBtn = wx.Button( self, label=_('Commit') )
		self.pasteBtn = wx.Button( self, label=_('Paste from Clipboard') )
		self.pasteBtn.SetToolTip( wx.ToolTip('\n'.join([
			_('Paste rows copied from a spreadsheet, starting at the selected row.'),
			_('Two columns: Laps to Go, Bib.  One column: Bib.'),
			_('Right-click a row to insert or delete rows.  Drag a row number to move a row.'),
		])) )
		self.pasteBtn.Bind( wx.EVT_BUTTON, lambda event: self.pasteFromClipboard() )
		self.commitBtn.Bind( wx.EVT_BUTTON, self.doCommit )
		self.hbs.Add( self.showingCategoryLabel, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=0 )
		self.hbs.Add( self.showingCategory, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=2 )
		self.hbs.Add( self.categoryLabel, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=18 )
		self.hbs.Add( self.categoryChoice, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=2 )
		self.hbs.Add( self.useTableToPullRidersCkBox, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=18 )
		self.hbs.Add( self.commitBtn, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=32 )
		self.hbs.Add( self.pasteBtn, flag=wx.LEFT | wx.ALIGN_CENTRE_VERTICAL, border=32 )
		
		#---------------------------------------------------------------
		self.colNameFields = (
			(_('Laps to Go'),			'lapsToGo',			'i'),
			('    ' + _('Bib'),			'pulledBib',		'i'),
			(_('Name'),					'pulledName',		's'),
			(_('Team'),					'pulledTeam',		's'),
			(_('Component'),			'pulledComponent',	's'),
			(_('Error'),				'pulledError',		's'),
		)
		self.colnames = [colName for colName, fieldName, dataType in self.colNameFields]
		self.iCol = dict( (fieldName, i) for i, (colName, fieldName, dataType) in enumerate(self.colNameFields) if fieldName )
		self.grid = ReorderableGrid( self )
		self.grid.CreateGrid( 0, len(self.colNameFields) )
		for col, (colName, fieldName, dataType) in enumerate(self.colNameFields):
			self.grid.SetColLabelValue( col, colName )
			attr = wx.grid.GridCellAttr()
			if dataType == 'i':
				attr.SetAlignment( wx.ALIGN_RIGHT, wx.ALIGN_TOP )
				attr.SetEditor( wx.grid.GridCellFloatEditor(precision=0) )
				attr.SetRenderer( wx.grid.GridCellFloatRenderer(precision=0) )
			elif dataType == 'f':
				attr.SetAlignment( wx.ALIGN_RIGHT, wx.ALIGN_TOP )
				attr.SetEditor( wx.grid.GridCellFloatEditor(precision=2) )
				attr.SetRenderer( wx.grid.GridCellFloatRenderer(precision=2) )
			elif dataType == 't':
				attr.SetAlignment( wx.ALIGN_RIGHT, wx.ALIGN_CENTRE )
				attr.SetEditor( TimeEditor() )
			
			self.grid.SetColAttr( col, attr )
		
		self.grid.Bind( wx.grid.EVT_GRID_CELL_CHANGED, self.onCellChange )
		self.grid.Bind( wx.grid.EVT_GRID_CELL_RIGHT_CLICK, self.onRightClick )
		self.grid.Bind( wx.grid.EVT_GRID_LABEL_RIGHT_CLICK, self.onRightClick )
		self.grid.Bind( wx.grid.EVT_GRID_EDITOR_CREATED, self.onEditorCreated )
		self.grid.Bind( wx.EVT_KEY_DOWN, self.onGridKey )
		self.grid.AutoSizeColumns( False )
		self.grid.AutoSizeRows( False )

		#---------------------------------------------------------------
		
		vsOverall.Add( self.hbs, 0, flag=wx.EXPAND|wx.ALL, border=4 )
		vsOverall.Add( self.grid, 1, flag=wx.EXPAND|wx.ALL, border=4 )
		self.SetSizer( vsOverall )
	
	def setCategory( self, category ):
		for i, c in enumerate(Model.race.getCategories( startWaveOnly=False ) if Model.race else [], 1):
			if c == category:
				SetCategory( self.categoryChoice, c )
				Model.setCategoryChoice( i, 'resultsCategory' )
				return
		SetCategory( self.categoryChoice, None )
		Model.setCategoryChoice( 0, 'resultsCategory' )
	
	def doChooseCategory( self, event ):
		Model.setCategoryChoice( self.categoryChoice.GetSelection(), 'resultsCategory' )
		self.refresh()
	
	def onUseTableToPullRiders( self, event ):
		race = Model.race
		if race and race.useTableToPullRiders != self.useTableToPullRidersCkBox.GetValue():
			race.useTableToPullRiders = self.useTableToPullRidersCkBox.GetValue()
			race.setChanged()
	
	def ensureSpareRows( self, rowUsed=-1 ):
		# Always keep spareRows empty rows after the last used row so that
		# any number of riders can be entered.
		rowsRequired = rowUsed + 1 + self.spareRows
		if self.grid.GetNumberRows() < rowsRequired:
			self.grid.AppendRows( rowsRequired - self.grid.GetNumberRows() )
	
	#---------------------------------------------------------------
	# Paste, insert and delete rows.
	#
	@staticmethod
	def isPasteKey( event ):
		return event.GetKeyCode() in (ord('V'), ord('v')) and event.CmdDown() and not event.AltDown()
	
	def onGridKey( self, event ):
		if self.isPasteKey( event ):
			self.pasteFromClipboard()
		else:
			event.Skip()
	
	def onEditorCreated( self, event ):
		event.GetControl().Bind( wx.EVT_KEY_DOWN, self.onEditorKey )
		event.Skip()
	
	def onEditorKey( self, event ):
		# The cell editor is nearly always open, so it gets the paste key.
		# A single value is pasted into the cell as usual.  Anything with rows or columns goes into the table.
		if self.isPasteKey( event ):
			text = self.getClipboardText()
			if '\t' in text or '\n' in text.strip():
				wx.CallAfter( self.pasteFromClipboard )
				return
		event.Skip()
	
	def getClipboardText( self ):
		text = ''
		if wx.TheClipboard.Open():
			try:
				data = wx.TextDataObject()
				if wx.TheClipboard.GetData( data ):
					text = data.GetText()
			finally:
				wx.TheClipboard.Close()
		return text or ''
	
	def closeEditor( self ):
		self.grid.SaveEditControlValue()	# Make sure the current edit is committed.
		self.grid.DisableCellEditControl()
	
	def lastUsedRow( self ):
		col = self.iCol['pulledBib']
		for row in range(self.grid.GetNumberRows()-1, -1, -1):
			if self.grid.GetCellValue(row, col).strip():
				return row
		return -1
	
	def pasteFromClipboard( self, row=None ):
		race = Model.race
		if not race or race.isTimeTrial:
			return
		
		pasteRows = parsePulledPaste( self.getClipboardText() )
		if not pasteRows:
			Utils.MessageOK( self, '\n\n'.join([
					_('Nothing to paste.'),
					_('Copy two columns from a spreadsheet: Laps to Go, Bib (or the Bib column only).'),
				]), _('Paste from Clipboard'), wx.ICON_WARNING )
			return
		
		self.closeEditor()
		if row is None:
			row = self.grid.GetGridCursorRow()
		row = max( row, 0 )
		
		colLapsToGo, colBib = self.iCol['lapsToGo'], self.iCol['pulledBib']
		overwritten = sum( 1 for r in range(row, min(row+len(pasteRows), self.grid.GetNumberRows())) if self.grid.GetCellValue(r, colBib).strip() )
		if overwritten and not Utils.MessageOKCancel( self, '\n\n'.join([
				'{}: {}'.format(_('Rows to paste'), len(pasteRows)),
				'{}: {}'.format(_('Existing rows that will be overwritten'), overwritten),
				_('To keep them, press Cancel and paste starting at an empty row.'),
			]), _('Paste from Clipboard') ):
			return
		
		self.ensureSpareRows( row + len(pasteRows) - 1 )
		for r, (lapsToGo, bib) in enumerate(pasteRows, row):
			self.grid.SetCellValue( r, colLapsToGo, str(lapsToGo) if lapsToGo else '' )
			self.grid.SetCellValue( r, colBib, str(bib) )
		
		# Tell the race to use the table - otherwise the pasted rows are discarded on the next refresh.
		self.useTableToPullRidersCkBox.SetValue( True )
		self.onUseTableToPullRiders( None )
		self.updateRowInfo()
	
	def onRightClick( self, event ):
		row = event.GetRow()
		if row < 0:
			return
		self.closeEditor()
		self.grid.SetGridCursor( row, max(self.grid.GetGridCursorCol(), 0) )
		
		menu = wx.Menu()
		for label, callback in (
				(_('Paste from Clipboard Starting Here'),	lambda event: self.pasteFromClipboard(row)),
				(None, None),
				(_('Insert Row Above'),						lambda event: self.insertRow(row)),
				(_('Insert Row Below'),						lambda event: self.insertRow(row+1)),
				(None, None),
				(_('Delete Row'),							lambda event: self.deleteRow(row)),
			):
			if label:
				self.Bind( wx.EVT_MENU, callback, menu.Append(wx.ID_ANY, label) )
			else:
				menu.AppendSeparator()
		self.PopupMenu( menu )
		menu.Destroy()
	
	def insertRow( self, row ):
		self.closeEditor()
		self.grid.InsertRows( row, 1 )
		self.ensureSpareRows( self.lastUsedRow() )
		self.updateRowInfo()
		self.grid.SetGridCursor( row, self.iCol['pulledBib'] )
	
	def deleteRow( self, row ):
		self.closeEditor()
		colLapsToGo = self.iCol['lapsToGo']
		# If the row starts a Laps to Go group, the next row becomes the start of the group.
		lapsToGo = self.grid.GetCellValue( row, colLapsToGo ).strip()
		if lapsToGo and row + 1 < self.grid.GetNumberRows() and not self.grid.GetCellValue( row+1, colLapsToGo ).strip():
			self.grid.SetCellValue( row+1, colLapsToGo, lapsToGo )
		self.grid.DeleteRows( row, 1 )
		self.ensureSpareRows( self.lastUsedRow() )
		self.updateRowInfo()
	
	def updateRowInfo( self ):
		# Update the name, team, component and error of all rows from the Laps to Go and Bib.
		success, info = self.getRaceInfo()
		if not success:
			return
		race, category, results, laps = info
		
		colLapsToGo, colBib = self.iCol['lapsToGo'], self.iCol['pulledBib']
		lapsToGoLast = 1
		for row in range(self.grid.GetNumberRows()):
			lapsToGo = int( '0' + re.sub('[^0-9]', '', self.grid.GetCellValue(row, colLapsToGo)) ) or lapsToGoLast
			bib = int( '0' + re.sub('[^0-9]', '', self.grid.GetCellValue(row, colBib)) )
			if bib:
				lapsToGoLast = lapsToGo
				name, team, component = getRiderInfo( bib )
				error = self.getError( bib, lapsToGo, laps )
			else:
				name = team = component = error = ''
			self.grid.SetCellValue( row, self.iCol['pulledName'], name )
			self.grid.SetCellValue( row, self.iCol['pulledTeam'], team )
			self.grid.SetCellValue( row, self.iCol['pulledComponent'], component )
			self.grid.SetCellValue( row, self.iCol['pulledError'], error )
		
		wx.CallAfter( self.grid.AutoSizeColumns, False )
	
	def doCommit( self, event ):
		self.commit()
		self.refresh()
	
	def getCategory( self ):
		race = Model.race
		if not race:
			category = None
		else:
			category = race.getCategoryStartWave( FixCategories(self.categoryChoice, getattr(race, 'resultsCategory', 0)) )
		categoryName = category.fullname if category else ''
		if categoryName != self.showingCategory.GetLabel():
			self.showingCategory.SetLabel( categoryName )
			self.hbs.Layout()
		return category
	
	def getRaceInfo( self ):
		race = Model.race
		if not race:
			return False, []
			
		category = self.getCategory()
		if not category:
			return False, []

		results = GetResults( category )
		if not results or not results[0].lapTimes:
			return False, []

		return True, [race, category, results, len(results[0].lapTimes)]
	
	def getError( self, bib, lapsToGo, laps ):
		if not bib:
			return ''
		if not lapsToGo:
			lapsToGo = 1
		success, info = self.getRaceInfo()
		if not success:
			return ''
		race, category, results, laps = info
		
		if bib not in race.riders:
			return _('Bib not in Race')
		if race.getCategory(bib) != category:
			return _('Bib not in Category')
		rider = race.riders[bib]
		if rider.status not in (Model.Rider.Pulled, Model.Rider.Finisher):
			return '{}: {}'.format(_('Bib has non-Finisher Status'), Model.Rider.statusNames[rider.status])			
		if lapsToGo >= laps:
			return '{}: {}'.format(_('Laps To Go exceeds Race Laps'), laps )
		if lapsToGo <= 0:
			return '{}'.format(_('Laps To Go must be >= 0') )
		return ''
	
	def onCellChange( self, event ):
		row, col = event.GetRow(), event.GetCol()
		colName = self.colNameFields[col][1]
		self.ensureSpareRows( row )

		if colName == 'pulledBib' or colName == 'lapsToGo':
			bib = int( '0' + re.sub( '[^0-9]', '', self.grid.GetCellValue(row, self.iCol['pulledBib'])) )
			for r in range(row, -1, -1):
				lapsToGo = int( '0' + self.grid.GetCellValue(r, self.iCol['lapsToGo']) )
				if lapsToGo:
					break
			if not lapsToGo:
				lapsToGo = 1
			
			success, info = self.getRaceInfo()
			if not success:
				return
			race, category, results, laps = info
			
			name, team, component = getRiderInfo(bib)
			self.grid.SetCellValue( row, self.iCol['pulledName'], name )
			self.grid.SetCellValue( row, self.iCol['pulledTeam'], team )
			self.grid.SetCellValue( row, self.iCol['pulledComponent'], component )
			self.grid.SetCellValue( row, self.iCol['pulledError'], self.getError(bib, lapsToGo, laps) )
					
			wx.CallAfter( self.grid.AutoSizeColumns, False )
	
	def setRow( self, bib, lapsToGo, laps, row, updateGrid=True ):
		name, team, component = getRiderInfo(bib)
		values = {
			'pulledBib':bib, 'pulledName':name, 'pulledTeam':team, 'pulledComponent':component,
			'pulledError':self.getError(bib, lapsToGo, laps), 'lapsToGo':lapsToGo
		}		
		for col, (name, attr, valuesType) in enumerate(self.colNameFields):
			self.grid.SetCellValue( row, col, str(values[attr]) )
		return values
	
	def getRow( self, row ):
		values = {'row':row}
		for col, (name, attr, dataType) in enumerate(self.colNameFields):
			v = self.grid.GetCellValue( row, col ).strip()
			if dataType == 'i':
				v = ''.join( c for c in v if c.isdigit() )
				v = int( v or 0 )
			elif dataType == 'f':
				v = ''.join( c for c in v if c.isdigit() or c == '.')
				v = float( v or 0.0 )
			elif dataType == 't':
				v = Utils.StrToSeconds( v or '' )
				
			values[attr] = v
		
		return values
		
	def updateGrid( self ):
		self.grid.ClearGrid()
		
		success, info = self.getRaceInfo()
		if not success:
			return
		race, category, results, laps = info
		
		if race.isTimeTrial:
			return
		
		Pulled = Model.Rider.Pulled
		pulled = []
		for rr in results:
			if race.riders[rr.num].status == Pulled:
				pulled.append( getPulledCmpTuple(rr, race.riders[rr.num], laps, False) )
		pulled.sort()
		bibLapsToGo = { p[-1].num:abs(p[0]) for p in pulled }
		pulled = [p[-1] for p in pulled]
		
		Utils.AdjustGridSize( self.grid, len(pulled) + self.spareRows )
		for row, rr in enumerate(pulled):
			self.setRow( rr.num, bibLapsToGo[rr.num], laps, row )
		
		# Remove repeated lapsToGo entries.
		col = self.iCol['lapsToGo']
		for row in range(self.grid.GetNumberRows()-1, 0, -1):
			if self.grid.GetCellValue( row, col) == self.grid.GetCellValue( row-1, col):
				self.grid.SetCellValue( row, col, '')
		
		self.grid.AutoSizeColumns( False )								# Resize to fit the column name.
		self.grid.AutoSizeRows( False )
	
	def refresh( self ):
		# The checkbox is not saved with the window, so restore it from the race.
		# Otherwise the next commit would silently switch the table off.
		if Model.race:
			self.useTableToPullRidersCkBox.SetValue( bool(Model.race.useTableToPullRiders) )
		
		success, info = self.getRaceInfo()
		if not success:
			return self.updateGrid()
		race, category, results, laps = info
		if race.isTimeTrial:
			self.grid.SaveEditControlValue()	# Make sure the current edit is committed.
			self.grid.DisableCellEditControl()
			self.grid.ClearGrid()
			return
		col = self.iCol['pulledBib']
		tableBibs = set( int('0' + self.grid.GetCellValue(row, col)) for row in range(self.grid.GetNumberRows()) )
		tableBibs.discard( 0 )
		if not tableBibs:
			return self.updateGrid()
		
		Pulled = Model.Rider.Pulled
		allBibs = set( rr.num for rr in results )
		if not allBibs >= tableBibs:
			return self.updateGrid()
		pulledBibs = set( rr.num for rr in results if race.riders[rr.num].status == Pulled )
		if not tableBibs >= pulledBibs:
			return self.updateGrid()
		
	def commit( self ):
		self.grid.SaveEditControlValue()	# Make sure the current edit is committed.
		self.grid.DisableCellEditControl()
		
		race = Model.race
		if not race:
			return
		race.useTableToPullRiders = self.useTableToPullRidersCkBox.GetValue()
		if not race.useTableToPullRiders:
			self.grid.ClearGrid()
			Utils.AdjustGridSize( self.grid, self.spareRows )
			return
		
		rows = [self.getRow(r) for r in range(self.grid.GetNumberRows())]
		rows = [rv for rv in rows if rv['pulledBib']]
		
		# Fix any missing data lapsToGo in the table.
		lapsToGoLast = 1
		for rv in rows:
			if not rv['lapsToGo']:
				rv['lapsToGo'] = lapsToGoLast
			lapsToGoLast = rv['lapsToGo']
			
		success, info = self.getRaceInfo()
		if not success:
			return False
		race, category, results, laps = info
		
		changed = False
		Finisher, Pulled = Model.Rider.Finisher, Model.Rider.Pulled
		tStatusPrev = {}
		for rr in results:
			rider = race.riders.get(rr.num, None)
			if not rider or race.getCategory(rr.num) != category:
				continue
			if rider.status == Pulled:
				tStatusPrev[rr.num] = rider.tStatus
				rider.setStatus( Finisher )
				changed = True
		
		lapsToGoPulled = defaultdict( list )
		for rv in rows:
			lapsToGoPulled[rv['lapsToGo']].append( rv['pulledBib'] )
			
		for lapsToGo, bibs in lapsToGoPulled.items():
			if lapsToGo <= 0:
				continue
			for seq, bib in enumerate(bibs):
				try:
					rider = race.riders[bib]
				except KeyError:
					continue
				
				# Only pull riders the Error column accepts.  In particular, do not
				# change a DNF, DNS or DQ rider back to Pulled because the bib is still in the table.
				if rider.status not in (Finisher, Pulled) or race.getCategory(bib) != category:
					continue
					
				# A Pulled rider needs a status time.  Without one, RiderDetail
				# sets it to zero, which removes all the rider's laps.
				# Keep an existing time, otherwise use just after the last recorded time.
				tStatus = tStatusPrev.get(bib, None) or rider.tStatus
				if not tStatus:
					tStatus = (rider.times[-1] + 1.0) if rider.times else None
				rider.setStatus( Pulled, tStatus )
				rider.pulledLapsToGo = lapsToGo
				rider.pulledSequence = seq
				changed = True

		if changed:
			race.setChanged()
		self.updateGrid()

if __name__ == '__main__':
	app = wx.App(False)
	app.SetAppName("CrossMgr")
	
	Utils.disable_stdout_buffering()
	
	race = Model.newRace()
	race._populate()
	
	fnameRiderInfo = os.path.join(Utils.getHomeDir(), 'CrossMgrSimulation', 'SimulationRiderData.xlsx')
	sheetName = 'Registration'
	
	race.excelLink = ExcelLink()
	race.excelLink.setFileName( fnameRiderInfo )
	race.excelLink.setSheetName( sheetName )
	race.excelLink.setFieldCol( {'Bib#':0, 'LastName':1, 'FirstName':2, 'Team':3} )
	
	mainWin = wx.Frame(None, title="Pulled", size=(800,700) )
	pulled = Pulled( mainWin )
	mainWin.Show()
	
	pulled.refresh()	
	app.MainLoop()
