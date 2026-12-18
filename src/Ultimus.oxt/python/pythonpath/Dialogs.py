########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

"""
Module for generating dynamic dialogs
i.e. dialogs that auto-adjust their layout based on contents and
external constraints

Copyright 2020 by Massimo Del Fedele
"""
import os
import inspect
from datetime import date
# pyrefly: ignore [missing-import]
import uno
# pyrefly: ignore [missing-import]
import unohelper

# pyrefly: ignore [missing-import]
from com.sun.star.style.VerticalAlignment import MIDDLE as VA_MIDDLE

# pyrefly: ignore [missing-import]
from com.sun.star.awt import Size
# pyrefly: ignore [missing-import]
from com.sun.star.awt import XActionListener, XTextListener
# pyrefly: ignore [missing-import]
from com.sun.star.task import XJobExecutor

# pyrefly: ignore [missing-import]
from com.sun.star.awt import XTopWindowListener

# pyrefly: ignore [missing-import]
from com.sun.star.util import MeasureUnit

# pyrefly: ignore [missing-import]
from com.sun.star.awt.MessageBoxButtons import (
    BUTTONS_OK,
    BUTTONS_YES_NO,
    BUTTONS_YES_NO_CANCEL,
    DEFAULT_BUTTON_NO,
    DEFAULT_BUTTON_YES,
)
# pyrefly: ignore [missing-import]
from com.sun.star.awt.MessageBoxType import (
    INFOBOX,
    WARNINGBOX,
    ERRORBOX,
    QUERYBOX,
)
# pyrefly: ignore [missing-import]
from com.sun.star.awt.MessageBoxResults import YES, NO, CANCEL

from LeenoConfig import Config
import LeenoUtils


def getCurrentPath():
    ''' get current script's path '''
    return os.path.dirname(os.path.abspath(inspect.getfile(inspect.currentframe())))


def getParentWindowSize():
    '''
        Get Size of parent window in order to
        be able to create a dialog on center of it
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager
    toolkit = serviceManager.createInstanceWithContext(
        "com.sun.star.awt.Toolkit", ctx)

    oWindow = toolkit.getActiveTopWindow()
    if oWindow is None:
        oDesktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx)
        oDoc = oDesktop.getCurrentComponent()

        oView = oDoc.getCurrentController()
        oWindow = oView.getFrame().getComponentWindow()
    rect = oWindow.getPosSize()
    return rect.Width, rect.Height


def getScreenInfo():
    '''
    Get screen size
    '''
    ctx = LeenoUtils.getComponentContext()
    oToolkit = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.awt.Toolkit", ctx)
    aWorkArea = oToolkit.WorkArea
    nWidht = aWorkArea.Width
    nHeight = aWorkArea.Height

    return nWidht, nHeight


def getScaleFactors():
    '''
    Dialog positions are scaled by weird factors
    so we need to figure them out before proceeding
    pix = appfont / scale
    appfont = pix * scale

    '''
    doc = LeenoUtils.getDocument()
    docframe = doc.getCurrentController().getFrame()
    docwindow = docframe.getContainerWindow()

    sc = docwindow.convertSizeToPixel(Size(1000, 1000), MeasureUnit.APPFONT)

    return 1000.0 / float(sc.Width), 1000.0 / float(sc.Height)

def getImageSize(Image):
    '''
    gets the size of a given image
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    imageModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlImageControlModel")
    image = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlImageControl")
    image.setModel(imageModel)
    imageModel.ImageURL = uno.systemPathToFileUrl(os.path.join(getCurrentPath(), Image))
    size = imageModel.Graphic.SizePixel
    imageModel.dispose()
    return size.Width,  size.Height

def getBigIconSize():
    '''
    Get 'best' size for a big dialog icon
    (like the one of alert and ok dialogs)
    '''
    scWidth,  scHeight = getScreenInfo()
    siz = min(scWidth, scHeight)
    siz = int(siz / 20)

    return siz, siz


def getTextBox(txt, FontName=None):
    '''
    Get the size needed to display a multiline text box
    FontName: carattere con cui misurare il testo (predefinito se None)
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    textModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlFixedTextModel")
    if FontName:
        textModel.FontName = FontName
    text = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlFixedText")
    text.setModel(textModel)
    text.setText(txt)
    size = text.getMinimumSize()
    textModel.dispose()
    return size.Width,  size.Height


def getEditBox(txt):
    '''
    Get the size needed to display a multiline edit field
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    editModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlEditModel")
    edit = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlEdit")
    edit.setModel(editModel)
    edit.setText(txt)
    size = edit.getMinimumSize()
    editModel.dispose()
    return size.Width,  size.Height


def getListBoxSize(items):
    '''
    Get the size needed to display a list box
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    textModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlFixedTextModel")
    text = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlFixedText")
    text.setModel(textModel)
    maxW = 0
    maxH = 0
    for item in items:
        text.setText(item)
        size = text.getMinimumSize()
        maxW = max(maxW, size.Width)
        maxH = max(maxH, size.Height)
    if maxH == 0:
        text.setText('X')
        maxH = text.getMinimumSize().Height
    textModel.dispose()
    return maxW, maxH


def getRadioButtonSize(label):
    '''
    Get the size needed to display a radio button
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    rbModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlRadioButtonModel")
    rb = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlRadioButton")
    rb.setModel(rbModel)
    rb.setLabel(label)
    size = rb.getMinimumSize()
    rbModel.dispose()
    return size.Width,  size.Height


def getRadioButtonHeight():
    '''
    Get the height needed to display a radio button
    BEWARE : SIZE IN PIXEL !
    '''
    return getRadioButtonSize("X")[1]


def getCheckBoxSize(label):
    '''
    Get the size needed to display a checkbox
    BEWARE : SIZE IN PIXEL !
    '''
    ctx = LeenoUtils.getComponentContext()
    serviceManager = ctx.ServiceManager

    cbModel = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlCheckBoxModel")
    cb = serviceManager.createInstance(
        "com.sun.star.awt.UnoControlCheckBox")
    cb.setModel(cbModel)
    cb.setLabel(label)
    size = cb.getMinimumSize()
    cbModel.dispose()
    return size.Width,  size.Height


def getCheckBoxHeight():
    '''
    Get the height needed to display a checkbox
    BEWARE : SIZE IN PIXEL !
    '''
    return getCheckBoxSize("X")[1]


def getButtonSize(txt, Icon=None):
    '''
    Get 'best' button size in a dialog
    based on text
    '''
    width,  height = getTextBox(txt)
    if Icon is not None:
        width += 32
        height = max(height, 24)
    return width + 15, height + 15


def getDefaultPath():
    '''
    returns stored last used path, if any
    otherwise returns calling document base path
    '''
    oPath = Config().read('Generale', 'ultimo_percorso')
    if oPath is None:
        oDoc = LeenoUtils.getDocument()
        oPath = oDoc.getURL()
        if oPath is not None and oPath != '':
            oPath = uno.fileUrlToSystemPath(oPath)

    # be sure that we return a path
    return os.path.join(oPath, '')


def storeLastPath(oPath):
    '''
    store the folder of given path item to config
    if a file path is given, we strip the file part
    '''
    oPath = os.path.dirname(oPath)
    oPath = os.path.join(oPath, '')
    Config().write('Generale', 'ultimo_percorso', oPath)


def shortenPath(pth, width):
    '''
    short a path adding ... in front
    baset on a maximum allowed field width
    '''
    if pth is None:
        return pth

    # check if no need to shorten
    #w, h = getTextBox(pth)
    w, h = getEditBox(pth)
    if w <= width:
        return pth
    n = len(pth) - 3
    while n > 0:
        s = '...' + pth[-n:]
        #w, h = getTextBox(s)
        w, h = getEditBox(s)
        if w <= width:
            return s
        n -= 1
    return '...'


MINBTNWIDTH = 100

class DialogException(Exception):

    '''
    Base class for all dialog exceptions
    '''
    pass


class AbstractError(DialogException):
    '''
    Try to instantiate base class DialogItem
    '''
    def __init__(self):
        ''' constructor '''
        self.message = "Can't instantiate abstract class"


class LayoutError(DialogException):
    ''' Error during layout calculation in dialogs '''

    def __init__(self):
        ''' constructor '''
        self.message = 'Layout error'


'''
Dialog items alignment when size is bigger than mininum one
'''
HORZ_ALIGN_LEFT = 1
HORZ_ALIGN_CENTER = 2
HORZ_ALIGN_RIGHT = 4

VERT_ALIGN_TOP = 8
VERT_ALIGN_CENTER = 16
VERT_ALIGN_BOTTOM = 32

MIN_SPACER_SIZE = 10

DIALOG_BORDERS = 10

GROUPBOX_TOP_BORDER = 25
GROUPBOX_BOTTOM_BORDER = 10
GROUPBOX_LEFT_BORDER = 10
GROUPBOX_RIGHT_BORDER = 10


class DialogItem(unohelper.Base, XTextListener, XActionListener):
    '''
    Base class for every dialog item
    '''
    def __init__(
        self,  Id=None,
        MinWidth=None, MinHeight=None,
        MaxWidth=None, MaxHeight=None,
        FixedWidth=None, FixedHeight=None,
        InternalHandler=None
    ):
        ''' constructor '''

        self._minWidth = MinWidth
        self._minHeight = MinHeight

        self._maxWidth = MaxWidth
        self._maxHeight = MaxHeight

        self._fixedWidth = FixedWidth
        self._fixedHeight = FixedHeight

        self._x = 0
        self._y = 0

        self._width = 0
        self._height = 0

        self.align = HORZ_ALIGN_LEFT | VERT_ALIGN_TOP
        self._id = Id

        # we support "internal" handlers for events
        # if a control has an internal handler, it gets called when there's
        # an interaction with the control. If the handler returns true the
        # event is NOT propagated to main handler, otherwise it is
        # This is done to allow to build combined widgets
        # the handler prototype is:
        # internalHandler(self, owner, cmdStr)
        # where owner is the owning dialog and cmdStr is the command string
        self._internalHandler = InternalHandler

        # we need both owning dialog and UNO widget pointers
        # so we can act on running dialogs
        self._owner = None
        self._UNOControl = None
        self._UNOControlModel = None

    def _fixup(self):
        '''
        to be redefined if widget needs to adapt to size changes
        '''
        pass

    def _adjustSize(self):
        ''' calculate min size and adjust considering minimum, maximum and fixed ones '''

        # calculate minimum size (depending on object)
        self._width,  self._height = self.calcMinSize()

        # adjust it

        # fixed size takes precedence
        if self._fixedWidth is not None:
            self._width = self._fixedWidth
        else:
            if self._minWidth is not None:
                self._width = max(self._width,   self._minWidth)
            if self._maxWidth is not None:
                self._width = min(self._width,   self._maxWidth)

        if self._fixedHeight is not None:
            self._height = self._fixedHeight
        else:
            if self._minHeight is not None:
                self._height = max(self._height,   self._minHeight)
            if self._maxHeight is not None:
                self._height = min(self._height,   self._maxHeight)

        return self._width,  self._height

    def calcMinSize(self):
        '''
        gets minimum control size (from content / type)
        MUST be defined in derived classes
        '''
        raise AbstractError

    def _equalizeElements(self):
        '''
        This one is meant for grouping controls
        like Sizers or GroupBox
        '''
        pass

    def _adjustLayout(self):
        '''
        This one is meant for grouping controls
        like Sizers or GroupBox
        '''
        pass

    def dump(self,   indent):
        '''
        bring a string representation of object
        '''
        res = 4 * indent * ' ' + type(self).__name__ + ': {'
        res += f'Id:{self._id}'
        res += f', X:{self._x}, Y:{self._y}'
        res += f',  Width:{self._width}, Height:{self._height}'
        if self._fixedWidth is not None:
            res += f', fixedWidth:{self._fixedWidth}'
        else:
            if self._minWidth is not None:
                res += f', minWidth:{self._minWidth}'
            if self._maxWidth is not None:
                res += f', maxWidth:{self._maxWidth}'

        if self._fixedHeight is not None:
            res += f', fixedHeight:{self._fixedHeight}'
        else:
            if self._minHeight is not None:
                res += f', minHeight:{self._minHeight}'
            if self._maxHeight is not None:
                res += f', maxHeight:{self._maxHeight}'

        return res

    def __repr__(self):
        '''
        convert object to string
        '''
        return self.dump(0)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {}

    def _initControl(self, oControl):
        '''
        do some special initialization
        (needed, for example, for droplists...)
        '''
        pass

    def _getModelName(self):
        '''
        this MUST be redefined for classes that don't use
        the standard model naming
        '''
        clsName = type(self).__name__
        return "com.sun.star.awt.UnoControl" + clsName + "Model"

    def _addUnoItems(self,  owner):
        '''
        Add uno item(s) to owning UNO dialog
        '''
        dialogModel = owner._dialogModel
        dialogContainer = owner._dialogContainer

        # create the control
        modelName = self._getModelName()
        oControlModel = dialogModel.createInstance(modelName)

        # still dont' know why, but we've got to scale items coordinates
        # so get the factors
        xScale,  yScale = getScaleFactors()

        # set base properties (position, size)
        uno.invoke(oControlModel, "setPropertyValue",  ("PositionX",  int(self._x * xScale)))
        uno.invoke(oControlModel, "setPropertyValue",  ("PositionY",  int(self._y * yScale)))
        uno.invoke(oControlModel, "setPropertyValue",  ("Width",  int(self._width * xScale)))
        uno.invoke(oControlModel, "setPropertyValue",  ("Height",  int(self._height * yScale)))

        # set control's specific properties
        props = self.getProps()
        for key,  val in props.items():
            if val is not None:
                uno.invoke(oControlModel, "setPropertyValue", (key,  val))

        if self._id is None:
            self._id = owner._getNextId()
        oControlModel.Name = self._id

        # insert the control into dialog
        dialogModel.insertByName(self._id, oControlModel)

        # store the control model and the control for running usage
        self._UNOControlModel = oControlModel
        self._UNOControl = dialogContainer.getControl(self._id)

        # if needed, do some special initialization
        self._initControl(self._UNOControl)

        # store owner pointer too
        self._owner = owner

        # setup event handlers
        # if control doesn't accept them, just do nothing
        try:
            self._UNOControl.addActionListener(self)
        except AttributeError:
            pass

        try:
            self._UNOControl.addTextListener(self)
        except AttributeError:
            pass

    def _destruct(self):
        '''
        removes all reference to owner and UNO widget
        so we know that dialog is not in running state
        '''
        self._UNOControlModel = None
        self._UNOControl = None
        self._owner = None

    def actionPerformed(self, oActionEvent):
        '''
        EVENT HANDLER
        an action on underlying widget happened
        '''
        param = self.widgetEvent(oActionEvent)

        # check if widget has an internal handler attached
        # if it does, call the handler and stop processing if
        # it returns True
        if self._internalHandler is not None:
            if self._internalHandler(self, param):
                return

        # do the dialog level event processing
        self._owner.actionPerformed(self, self._id, param)

    def textChanged(self, textEvent):
        '''
        EVENT HANDLER
        an action on underlying widget happened
        '''
        param = self.widgetEvent(textEvent)
        self.owner.actionPerformed(self, self._id, param)

    def _presetWidgets(self):
        '''
        NEEDED ONLY FOR LISTBOX/DROPDOWN
        used to pre-set the dropdown content
        must be done with dialog visible
        '''
        pass

    def widgetEvent(self, evt):
        '''
        widget event handler
        shall do widget-dependent process for each control
        and return a 'parameter' to send to dialog event handler
        MUST BE REDEFINED FOR WIDGETS HANDLING EVENTS
        '''
        return ''

    def getData(self):
        ''' be redefined '''
        return None

    def setData(self, d):
        ''' be redefined '''
        pass


class Spacer(DialogItem):
    ''' A virtual widget used to leave space among other widgets'''

    def __init__(self,  MinSize=None):
        ''' constructor '''
        if MinSize is None:
            MinSize = MIN_SPACER_SIZE
        super().__init__(MinWidth=MinSize,  MinHeight=MinSize)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return self._minWidth, self._minHeight

    def _addUnoItems(self,  owner):
        ''' DO NOTHING'''
        pass


class Sizer(DialogItem):
    '''
    Base class for horizontal and vertical sizers
    Every dialog MUST contain exactly one sizer
    '''
    def __init__(self, *, Id=None, Items):
        ''' constructor '''
        super().__init__(Id=Id)
        if Items is None:
            Items = []
        self._items = Items
        self._x = 0
        self._y = 0
        self._width = 0
        self._height = 0

    def dump(self, indent):
        '''
        bring a string representation of object
        '''
        res = super().dump(indent) + '\n'
        for item in self._items:
            res += item.dump(indent + 1) + '\n'
        res += 4 * indent * ' ' + '}'
        return res

    def add(self, *items):
        '''
        Add widgets to sizer
        '''
        for item in items:
            self._items.append(item)

    def _addUnoItems(self, owner):
        '''
        fill UNO dialog with items
        '''
        for item in self._items:
            item._addUnoItems(owner)

    def _destruct(self):
        '''
        removes all reference to owner and UNO widget
        so we know that dialog is not in running state
        '''
        for item in self._items:
            item._destruct()

    def _presetWidgets(self):
        """Inizializza preliminarmente i widget contenuti nel sizer."""
        for item in self._items:
            item._presetWidgets()

    def getWidget(self, wId):
        ''' get widget by ID'''
        if self._id == wId:
            return self
        for item in self._items:
            if hasattr(item,  'getWidget'):
                widget = item.getWidget(wId)
                if widget is not None:
                    return widget
            else:
                if wId == item._id:
                    return item
        return None

    def __getitem__(self, key):
        """Restituisce il widget corrispondente all'identificatore specificato."""
        return self.getWidget(key)


class HSizer(Sizer):
    '''
    Horizontal sizer
    Used to arrange controls horizontally
    '''
    def __init__(self, *, Id=None, Items=None):
        ''' constructor '''
        super().__init__(Id=Id, Items=Items)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        w = 0
        h = 0
        for item in self._items:
            # calculate min size for item
            itemMinWidth,  itemMinHeight = item._adjustSize()

            # store it to item, we'll need later on
            item._width,  item._height = itemMinWidth,  itemMinHeight

            # update our size
            w += itemMinWidth
            h = max(h, itemMinHeight)
        return w,  h

    def _equalizeElements(self):
        '''
        equalize elements inside container
        for hSizer, that means to put all of them at max height
        '''
        maxH = 0
        for item in self._items:
            maxH = max(maxH, item._height)
        for item in self._items:
            item._height = maxH
            item._equalizeElements()
        self.height = maxH

    def _adjustLayout(self):
        u"""
        based on requested size and (previously calculated) minimum size
        layout contained items
        WARNING : we need a PREVIOUS call to calcMinSize and  _equalizeElements ¯on widget three
        """
        xOrg,  yOrg = self._x,  self._y

        # store previous origin, we need it later
        curXOrg,  curYOrg = xOrg,  yOrg

        # get total of contained elements size
        totW = 0
        for item in self._items:
            totW += item._width

        # this is an hSizer, so we shall divide horizontal spare space
        # between items somehow. if there's some Spacer inside, divide
        # the space among them. Oterwise divide the space among contained
        # items based on their sizes. Not an easy task...
        dW = self._width - totW
        if dW > 0:
            # count spacer items
            nSpacers = 0
            for item in self._items:
                if isinstance(item, Spacer):
                    nSpacers += 1

            # it we've got spacers, divide tspaces among them
            if nSpacers > 0:
                # the size must contain spacer's minimum size
                # so se add it BEFORE dividing
                dW += nSpacers * MIN_SPACER_SIZE

                space = int(dW / nSpacers)
                lastSpace = dW - space * (nSpacers - 1)
                n = 0
                for item in self._items:
                    if isinstance(item, Spacer):
                        n += 1
                        if n == nSpacers:
                            sp = lastSpace
                        else:
                            sp = space
                        item._width = sp
                        # set item position
                        item._x,  item._y = curXOrg,  curYOrg
                        # move to next item
                        curXOrg += sp
                    else:
                        # set item position
                        item._x,  item._y = curXOrg,  curYOrg
                        # move to next item
                        curXOrg += item._width
            else:
                # no spacers inside, we shall divide space between items
                # but NOT for items with fixed size

                # calculate at first the ratio of items space / total space
                widths = []
                totw = 0
                for item in self._items:
                    if item._fixedWidth is None:
                        totw += item._width
                        widths.append(item._width)
                ratios = []
                for item in widths:
                    ratios.append(item / totw)

                # now divide the space between items
                # last space gets the remainder
                spaceRemainder = dW
                iItem = 0
                for item in self._items:
                    if item._fixedWidth is None:
                        itemSpace = int(dW * ratios[iItem])
                        if iItem < len(ratios) - 1:
                            item._width += itemSpace
                            spaceRemainder -= itemSpace
                        else:
                            item._width += spaceRemainder
                        iItem += 1

                    # set item position
                    item._x,  item._y = curXOrg,  curYOrg
                    # move to next item
                    curXOrg += item._width
        else:
            # no space to divide, requested size identical to minimum
            for item in self._items:
                # set item position
                item._x,  item._y = curXOrg,  curYOrg
                # move to next item
                curXOrg += item._width

        # run _adjustLayout on all contained containers
        # and fixup contents, if needed
        for item in self._items:
            item._adjustLayout()
            item._fixup()


class VSizer(Sizer):
    '''
    Vertical sizer
    Used to arrange controls vertically
    '''
    def __init__(self, *, Id=None, Items=None):
        ''' constructor '''
        super().__init__(Id=Id, Items=Items)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        w = 0
        h = 0
        for item in self._items:
            # calculate min size for item
            itemMinWidth,  itemMinHeight = item._adjustSize()

            # store it to item, we'll need later on
            item._width,  item._height = itemMinWidth,  itemMinHeight

            # update our size
            w = max(w, itemMinWidth)
            h += itemMinHeight
        return w,  h

    def _equalizeElements(self):
        '''
        equalize elements inside container
        for hSizer, that means to put all of them at max height
        '''
        maxW = 0
        for item in self._items:
            maxW = max(maxW,  item._width)
        for item in self._items:
            item._width = maxW
            item._equalizeElements()
        self._width = maxW

    def _adjustLayout(self):
        """
        based on requested size and (previously calculated) minimum size
        layout contained items
        WARNING : we need a PREVIOUS call to calcMinSize and  _equalizeElements ¯on widget three
        """
        xOrg,  yOrg = self._x,  self._y

        # store previous origin, we need it later
        curXOrg,  curYOrg = xOrg,  yOrg

        # get total of contained elements size
        totH = 0
        for item in self._items:
            totH += item._height

        # this is an hSizer, so we shall divide horizontal spare space
        # between items somehow. if there's some Spacer inside, divide
        # the space among them. Oterwise divide the space among contained
        # items based on their sizes. Not an easy task...
        dH = self._height - totH
        if dH > 0:
            # count spacer items
            nSpacers = 0
            for item in self._items:
                if isinstance(item, Spacer):
                    nSpacers += 1

            # it we've got spacers, divide tspaces among them
            if nSpacers > 0:
                # the size must contain spacer's minimum size
                # so we add it BEFORE dividing
                dH += nSpacers * MIN_SPACER_SIZE

                space = int(dH / nSpacers)
                lastSpace = dH - space * (nSpacers - 1)
                n = 0
                for item in self._items:
                    if isinstance(item, Spacer):
                        n += 1
                        if n == nSpacers:
                            sp = lastSpace
                        else:
                            sp = space
                        item._height = sp
                        # set item position
                        item._x,  item._y = curXOrg,  curYOrg
                        # move to next item
                        curYOrg += sp
                    else:
                        # set item position
                        item._x,  item._y = curXOrg,  curYOrg
                        # move to next item
                        curYOrg += item._height
            else:
                # no spacers inside, we shall divide space between items
                # but NOT for items with fixed size

                # calculate at first the ratio of items space / total space
                heights = []
                toth = 0
                for item in self._items:
                    if item._fixedHeight is None:
                        toth += item._height
                        heights.append(item._height)
                ratios = []
                for item in heights:
                    ratios.append(item / toth)

                # now divide the space between items
                # last space gets the remainder
                spaceRemainder = dH
                iItem = 0
                for item in self._items:
                    if item._fixedHeight is None:
                        itemSpace = int(dH * ratios[iItem])
                        if iItem < len(ratios) - 1:
                            item._height += itemSpace
                            spaceRemainder -= itemSpace
                        else:
                            item._height += spaceRemainder
                        iItem += 1

                    # set item position
                    item._x,  item._y = curXOrg,  curYOrg
                    # move to next item
                    curYOrg += item._height
        else:
            # no space to divide, requested size identical to minimum
            for item in self._items:
                # set item position
                item._x,  item._y = curXOrg,  curYOrg
                # move to next item
                curYOrg += item._height

        # run _adjustLayout on all contained containers
        for item in self._items:
            item._adjustLayout()
            item._fixup()


class FixedText(DialogItem):
    '''
    Fixed text box
    Display a box of text
    '''
    def __init__(self, *, Id=None,  Text='',
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 Align=0,
                 TextColor=None, BackgroundColor=None,
                 Border=0, BorderColor=None, FontName=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight)
        self._text = Text
        self._align = Align
        self._textColor = TextColor
        self._backgroundColor = BackgroundColor
        self._border = Border
        self._borderColor = BorderColor
        self._fontName = FontName

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getTextBox(self._text, self._fontName)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Label': self._text,
            'Align': self._align,
            'VerticalAlign': VA_MIDDLE,
            'TextColor': self._textColor,
            'BackgroundColor': self._backgroundColor,
            'Border': self._border,
            'BorderColor': self._borderColor,
            'FontName': self._fontName,
        }

    def dump(self,  indent):
        '''
        convert object to string
        '''
        txt = self._text.replace("\n", "\\n")
        return super().dump(indent) + f", Text: '{txt}'" + '}'

    def setText(self, txt):
        """Imposta il testo dell'etichetta e aggiorna il modello del controllo UNO."""
        self._text = txt
        if self._UNOControlModel is not None:
            self._UNOControlModel.Label = txt

    def getText(self):
        """Restituisce il testo dell'etichetta."""
        return self._text

    def setAlign(self, align):
        """Imposta l'allineamento del testo e aggiorna il modello del controllo UNO."""
        self._align = align
        if self._UNOControlModel is not None:
            self._UNOControlModel.Align = align

    def getAlign(self):
        """Restituisce l'allineamento del testo."""
        return self._align

    def getData(self):
        """Restituisce il testo del controllo."""
        return self.getText()

    def setData(self, d):
        """Imposta il testo del controllo."""
        self.setText(d)


class Edit(DialogItem):
    '''
    Editable text field
    '''
    def __init__(self, *, Id=None,  Text='',
                 ReadOnly=False,
                 Align=0,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight)
        self._text = Text
        self._readOnly = ReadOnly
        self._align = Align

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        if self._text != '':
            return getTextBox(self._text)
        else:
            return getTextBox('MMMMMMMMMM')

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Text': self._text,
            'Align': self._align,
            'VerticalAlign': VA_MIDDLE,
            'ReadOnly': self._readOnly,
        }

    def widgetEvent(self, evt):
        """Aggiorna il testo interno dal modello del controllo UNO e lo restituisce."""
        self._text = self._UNOControlModel.Text
        return self._text

    def dump(self,  indent):
        '''
        convert object to string
        '''
        txt = self._text.replace("\n", "\\n")
        return super().dump(indent) + f", Text: '{txt}'" + '}'

    def setText(self, txt):
        """Imposta il testo del campo di modifica e aggiorna il modello del controllo UNO."""
        self._text = txt
        if self._UNOControlModel is not None:
            self._UNOControlModel.Text = txt

    def getText(self):
        """Restituisce il testo del campo di modifica."""
        return self._text

    def getData(self):
        """Restituisce il testo del campo di modifica."""
        return self.getText()

    def setData(self, d):
        """Imposta il testo del campo di modifica."""
        self.setText(d)

class DateField(DialogItem):
    '''
    Editable date field
    '''
    def __init__(self, *, Id=None,  Date=date(2000, 1, 1),
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight)
        self.setDate(Date)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getTextBox('99/99/9999')

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Date': LeenoUtils.date2UnoDate(self._date),
            'Align': 0,
            'VerticalAlign': VA_MIDDLE,
        }

    def dump(self,  indent):
        '''
        convert object to string
        '''
        return super().dump(indent) + f", Date: '{self._date}'" + '}'

    def setDate(self, dat):
        """Imposta la data del campo e aggiorna il modello del controllo UNO."""
        self._date = dat
        if self._UNOControlModel is not None:
            d = LeenoUtils.date2UnoDate(self._date)
            self._UNOControlModel.Date = d

    def getDate(self):
        """Restituisce la data memorizzata nel controllo."""
        return self._date

    def getData(self):
        """Restituisce la data del controllo."""
        return self.getDate()

    def setData(self, d):
        """Imposta la data del controllo."""
        self.setDate(d)


class FileControl(HSizer):
    '''
    A text field with a button
    used to select a file
    '''
    def __init__(self, *, Id=None,  Path=None, Types="*.*",
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id)
        btnIcon = 'Icons-16x16/file.png'
        btnWidth, btnHeight = getEditBox(' ')
        if Path is None or Path == '':
            Path = getDefaultPath()
        #self.add(FixedText(Text=Path))
        self.add(Edit(Text='', ReadOnly=True))
        #self.add(Button(Id='select', Icon=btnIcon, FixedWidth=btnWidth, InternalHandler=self.pathHandler))
        self.add(Button(Id='select', Icon=btnIcon, FixedWidth=btnWidth, FixedHeight=btnHeight, InternalHandler=self.pathHandler))
        self._path = Path
        self._types = Types

    def _fixup(self):
        """Aggiorna la visualizzazione del percorso abbreviato nella casella di testo."""
        txtBox = self._items[0]
        w = txtBox._width
        txtBox.setText(shortenPath(self._path, w))

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {'Text': self._path}

    def dump(self,  indent):
        '''
        convert object to string
        '''
        pth = self._path
        return super().dump(indent) + f", Path: '{pth}'" + '}'

    # handler per il button di selezione path
    def pathHandler(self, owner, cmdStr):
        """Apre la selezione file e aggiorna il percorso selezionato."""
        file = FileSelect(est = self._types)
        if file is not None:
            self._path = file
            self._fixup()
        # stop event processing
        return True

    def setFileTypes(self, fTypes):
        """Imposta i tipi di file ammessi per la selezione."""
        self._types = fTypes

    def setPath(self, pth):
        """Imposta il percorso file e aggiorna il modello del controllo UNO."""
        self._path = pth
        if self._UNOControlModel is not None:
            self._UNOControlModel.Text = pth

    def getPath(self):
        """Restituisce il percorso file configurato."""
        return self._path

    def getData(self):
        """Restituisce il percorso file del controllo."""
        return self.getPath()

    def setData(self, d):
        """Imposta il percorso file del controllo."""
        self.setPath(d)


class PathControl(HSizer):
    '''
    A text field with a button
    used to select a path
    '''
    def __init__(self, *, Id=None,  Path=None,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id)
        btnIcon = 'Icons-16x16/folder.png'
        btnWidth, btnHeight = getEditBox(' ')
        if Path is None or Path == '':
            Path = getDefaultPath()
        self.add(Edit(Text='', ReadOnly=True))
        # self.add(Spacer())
        self.add(Button(Id='select', Icon=btnIcon, FixedWidth=btnWidth, FixedHeight=btnHeight, InternalHandler=self.pathHandler))
        self._path = Path

    def _fixup(self):
        """Aggiorna la visualizzazione del percorso abbreviato nella casella di testo."""
        txtBox = self._items[0]
        w = txtBox._width
        txtBox.setText(shortenPath(self._path, w))

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {'Text': self._path}

    def dump(self,  indent):
        '''
        convert object to string
        '''
        pth = self._path
        return super().dump(indent) + f", Path: '{pth}'" + '}'

    # handler per il button di selezione path
    def pathHandler(self, owner, cmdStr):
        """Apre la selezione cartella e aggiorna il percorso selezionato."""
        folder = FolderSelect()
        if folder is not None:
            folder = os.path.join(folder, '')
            self._path = folder
            self._fixup()
        # stop event processing
        return True

    def setPath(self, pth):
        """Imposta il percorso della cartella e aggiorna il modello del controllo UNO."""
        self._path = pth
        if self._UNOControlModel is not None:
            self._UNOControlModel.Text = pth

    def getPath(self):
        """Restituisce il percorso della cartella configurato."""
        return self._path

    def getData(self):
        """Restituisce il percorso della cartella del controllo."""
        return self.getPath()

    def setData(self, d):
        """Imposta il percorso della cartella del controllo."""
        self.setPath(d)


# class DateControl(HSizer):
#     '''
#     A text field with a button
#     used to select a date
#     '''
#     def __init__(self, *, Id=None,  Date=None,
#                  MinWidth=None, MinHeight=None,
#                  MaxWidth=None, MaxHeight=None,
#                  FixedWidth=None, FixedHeight=None,
#                  InternalHandler=None):
#         ''' constructor '''
#         super().__init__(Id=Id)
#         btnIcon = 'Icons-24x24/calendar.png'
#         btnWidth, btnHeight = getButtonSize('', Icon=btnIcon)
#         dateWidth, dummy = getTextBox('88 SETTEMBRE 9999XX')
#         if Date is None:
#             Date = date.today()
#         self.add(Edit(Text='', ReadOnly=True, FixedWidth=dateWidth))
#         # self.add(Spacer())
#         self.add(Button(Id=self._id +'.select', Icon=btnIcon, FixedWidth=btnWidth, InternalHandler=self.dateHandler))
#         self._date = Date

#     def _fixup(self):
#         """Aggiorna la casella di testo con la data formattata come stringa."""
#         txtBox = self._items[0]
#         txtBox.setText(LeenoUtils.date2String(self._date))

#     def getProps(self):
#         '''
#         Get control's properties (name+value)
#         to be set in UNO
#         MUST be redefined on each visible control
#         '''
#         return {'Text': LeenoUtils.date2String(self._date)}

#     def dump(self,  indent):
#         '''
#         convert object to string
#         '''
#         dat = self._date
#         return super().dump(indent) + f", Date: '{LeenoUtils.date2String(dat)}'" + '}'

#     # handler per il button di selezione data
#     def dateHandler(self, owner, cmdStr):
#         """Apre il calendario di selezione data e aggiorna il valore visualizzato."""
#         nDate = pickDate(self._date)
#         if nDate is not None:
#             self._date = nDate
#         self._fixup()
#         # stop event processing
#         return True

#     def setDate(self, dat):
#         """Imposta la data e aggiorna il testo nel modello del controllo UNO."""
#         self._date = dat
#         if self._UNOControlModel is not None:
#             self._UNOControlModel.Text = LeenoUtils.date2String(self._date)

#     def getDate(self):
#         """Restituisce la data memorizzata nel controllo."""
#         return self._date

#     def getData(self):
#         """Restituisce la data del controllo."""
#         return self.getDate()

#     def setData(self, d):
#         """Imposta la data del controllo."""
#         self.setDate(d)


class ImageControl(DialogItem):
    '''
    Fixed image
    Display an image
    '''
    def __init__(self, *, Id=None,  Image,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''

        # for images we do some smart sizing here...
        iW, iH = getImageSize(Image)
        ratio = iH / iW

        # take minimum sizes as the "true" minimum
        if MinWidth is not None:
            minH = int(MinWidth * ratio)
            if MinHeight is None or MinHeight < minH:
                MinHeight = minH
        elif MinHeight is not None:
            MinWidth = int(MinHeight / ratio)

        # take maximum sizes as the "true" maximum
        if MaxWidth is not None:
            maxH = int(MaxWidth * ratio)
            if MaxHeight is None or MaxHeight > maxH:
                MaxHeight = maxH
        elif MaxHeight is not None:
            MaxWidth = int(MaxHeight / ratio)

        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._image = Image


    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getBigIconSize()

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            "Border": 0,
            "ImageURL": uno.systemPathToFileUrl(os.path.join(getCurrentPath(), self._image)),
            "ScaleImage": True,
            "ScaleMode": 1
        }

    def dump(self,  indent):
        '''
        convert object to string
        '''
        return super().dump(indent) + f", Image: '{self._image}'" + '}'


class ProgressBar(DialogItem):
    '''
    ProgressBar
    Display a ProgressBar
    '''
    def __init__(self, *, Id=None, MinVal=0, MaxVal=100, Value=0,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._minVal = MinVal
        self._maxVal = MaxVal
        self._value = Value

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        # try to get an "optimal" size from current window
        pW, pH = getParentWindowSize()
        Width = int(2 * pW / 3)

        # correct the width just to be not too small nor too big
        ws,  hs = getScreenInfo()
        if Width < ws / 8:
            Width = int(ws / 8)
        elif Width > ws / 4:
            Width = int(ws / 4)

        return Width,  20

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        res = {
               "ProgressValueMin": self._minVal,
               "ProgressValueMax": self._maxVal,
               "ProgressValue": self._value}
        return res

    def dump(self,  indent):
        '''
        convert object to string
        '''
        return super().dump(indent) + '}'

    def setLimits(self,  minVal, maxVal):
        """Imposta i valori minimo e massimo della barra di avanzamento."""
        self._minVal = minVal
        self._maxVal = maxVal
        if self._UNOControlModel is not None:
            self._UNOControlModel.ProgressValueMin = minVal
            self._UNOControlModel.ProgressValueMax = maxVal

    def getLimits(self):
        """Restituisce la tupla con i valori minimo e massimo della barra di avanzamento."""
        return self._minVal, self._maxVal

    def setValue(self, val):
        """Imposta il valore corrente della barra di avanzamento."""
        self._value = val
        if self._UNOControlModel is not None:
            self._UNOControlModel.ProgressValue = val

    def getValue(self):
        """Restituisce il valore corrente della barra di avanzamento."""
        return self._value


class Button(DialogItem):
    '''
    Push button
    Display a push button which reacts to presses
    If 'RetVal' is given, button closes the dialog and returns this value
    If 'RetVal' is None, button DOESN'T close the dialog, but external handler is called
    '''
    def __init__(self, *, Id=None, Label='', RetVal=None, Icon=None,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 Align=0,
                 TextColor=None, BackgroundColor=None,
                 InternalHandler=None):
        ''' constructor '''
        if Id is None:
            Id = Label
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._label = Label
        self._retVal = RetVal
        self._icon = Icon
        self._textColor = TextColor
        self._backgroundColor = BackgroundColor

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getButtonSize(self._label, self._icon)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        res = {'Label': self._label}
        if self._icon is not None:
            res['ImageAlign'] = 0
            res['ImageURL'] = uno.systemPathToFileUrl(os.path.join(getCurrentPath(), self._icon))

        if self._textColor is not None:
           res['TextColor'] = self._textColor
        if self._backgroundColor is not None:
           res['BackgroundColor'] = self._backgroundColor
        return res

    def widgetEvent(self, evt):
        """Gestisce l'evento di clic sul pulsante e restituisce la stringa di azione."""
        return 'OnClick'

    def dump(self,  indent):
        '''
        convert object to string
        '''
        res = super().dump(indent)
        res += f", Label: '{self._label}'"
        res += f", Icon: '{self._icon}'" + '}'
        return res

    def setLabel(self, lbl):
        """Imposta l'etichetta del pulsante e aggiorna il modello del controllo UNO."""
        self._label = lbl
        if self._UNOControlModel is not None:
            self._UNOControlModel.Label = lbl

    def getLabel(self):
        """Restituisce l'etichetta del pulsante."""
        return self._label

    def getData(self):
        """Restituisce l'etichetta del pulsante."""
        return self.getLabel()

    def setData(self, d):
        """Imposta l'etichetta del pulsante."""
        self.setLabel(d)


class CheckBox(DialogItem):
    '''
    Checkbox
    Display a check box (aka option)
    '''
    def __init__(self, *, Id=None, Label='aLabel', State=False,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._label = Label
        self._state = State

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getCheckBoxSize(self._label)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Label': self._label,
            'State': int(self._state),
            'VerticalAlign': VA_MIDDLE,
        }

    def widgetEvent(self, evt):
        """Aggiorna lo stato booleano della casella e restituisce la stringa di azione."""
        self._state = True if self._UNOControlModel.State else False
        return "OnChange"

    def setState(self, state):
        """Imposta lo stato della casella di controllo e aggiorna il modello UNO."""
        self._state = state
        if self._UNOControlModel:
            self._UNOControlModel.State = self._state

    def getState(self):
        """Restituisce lo stato booleano della casella di controllo."""
        return self._state

    def dump(self, indent):
        '''
        convert object to string
        '''
        res = super().dump(indent)
        res += f", Label: '{self._label}'"
        res += f", State: '{self._state}'"
        return res

    def getData(self):
        """Restituisce lo stato della casella di controllo."""
        return self.getState()

    def setData(self, d):
        """Imposta lo stato della casella di controllo."""
        self.setState(d)


class ListBox(DialogItem):
    '''
    ListBox
    Display a list of strings
    '''
    def __init__(self, *, Id=None, List=None, Current=None,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._current = Current
        self.setList(List)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getListBoxSize(self._list)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Dropdown': True, # lista a cascata
            'Border': 2,
        }

    def _initControl(self, oControl):
        '''
        do some special initialization
        (needed, for example, for droplists...)
        '''
        oControl.DropDownLineCount = 10
        oControl.MultipleMode = False # selezione multipla
        self.setList(self._list)

    def _presetWidgets(self):
        '''
        NEEDED ONLY FOR LISTBOX/DROPDOWN
        used to pre-set the dropdown content
        must be done with dialog visible
        '''
        self.setCurrent(self._current)


    def widgetEvent(self, evt):
        ''' an action on underlying widget happened '''
        self._current = evt.ActionCommand
        return self._current

    def setCurrent(self, curr):
        """Imposta la voce selezionata nell'elenco e aggiorna il controllo UNO."""
        self._current= curr
        if self._UNOControl:
            self._UNOControl.selectItem(self._current, True)

    def getCurrent(self):
        """Restituisce la voce attualmente selezionata nell'elenco."""
        return self._current

    def dump(self, indent):
        '''
        convert object to string
        '''
        res = super().dump(indent)
        res += f", Items: '{self._list}'"
        res += f", Current: '{self._current}'"
        return res

    def setList(self, list):
        """Imposta gli elementi dell'elenco a discesa e ne aggiorna il controllo UNO."""
        if list is None:
            list = ()
        if type(list) == set:
            self._list = tuple(list)
        else:
            self._list = list
        if self._current not in list:
            if len(list) > 0:
                self._current = list[0]
            else:
                self._current = ''
        if self._current in list:
            itemIndex = list.index(self._current)
        else:
            itemIndex = -1
        if self._UNOControl is not None:
            count = self._UNOControl.getItemCount()
            if count > 0:
                self._UNOControl.removeItems(0, count)
            pos = 0
            for item in self._list:
                self._UNOControl.addItem(item, pos)
                pos += 1
            self._UNOControl.selectItem(self._current, True)
            self._UNOControl.makeVisible(itemIndex)

    def getList(self):
        """Restituisce la sequenza di elementi presenti nell'elenco."""
        return self._list

    def getData(self):
        """Restituisce la voce correntemente selezionata nell'elenco."""
        return self.getCurrent()

    def setData(self, d):
        """Imposta la voce selezionata nell'elenco."""
        self.setCurrent(d)


class ComboBox(DialogItem):
    '''
    ListBox
    Display a list of strings
    '''
    def __init__(self, *, Id=None, List=None, Current=None,
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._current = Current
        self.setList(List)

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getListBoxSize(self._list)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Dropdown': True,
            'Border': 2,
        }

    def _initControl(self, oControl):
        '''
        do some special initialization
        (needed, for example, for droplists...)
        '''
        oControl.DropDownLineCount = 10
        self.setList(self._list)

    def widgetEvent(self, evt):
        ''' an action on underlying widget happened '''
        self._current = self._UNOControlModel.Text
        return self._current

    def setCurrent(self, curr):
        """Imposta il valore di testo corrente della casella combinata."""
        self._current= curr
        if self._UNOControlModel:
            self._UNOControlModel.setText(curr)

    def getCurrent(self):
        """Restituisce il valore di testo corrente della casella combinata."""
        return self._current

    def dump(self, indent):
        '''
        convert object to string
        '''
        res = super().dump(indent)
        res += f", Items: '{self._list}'"
        res += f", Current: '{self._current}'"
        return res

    def setList(self, list):
        """Imposta gli elementi disponibili nella casella combinata e ne aggiorna il controllo UNO."""
        if list is None:
            list = ()
        if type(list) == set:
            self._list = tuple(list)
        else:
            self._list = list
        if self._UNOControl is not None:
            count = self._UNOControl.getItemCount()
            if count > 0:
                self._UNOControl.removeItems(0, count)
            pos = 0
            for item in self._list:
                self._UNOControl.addItem(item, pos)
                pos += 1
            self._UNOControl.setText(self._current)

    def getList(self):
        """Restituisce la sequenza di elementi presenti nella casella combinata."""
        return self._list

    def getData(self):
        """Restituisce il valore corrente della casella combinata."""
        return self.getCurrent()

    def setData(self, d):
        """Imposta il valore corrente della casella combinata."""
        self.setCurrent(d)


class RadioButton(DialogItem):
    '''
    Radio button
    Display a radio button connected with others
    '''
    def __init__(self, *, Id=None, Label='aLabel',
                 MinWidth=None, MinHeight=None,
                 MaxWidth=None, MaxHeight=None,
                 FixedWidth=None, FixedHeight=None,
                 InternalHandler=None):
        ''' constructor '''
        super().__init__(Id=Id,
                         MinWidth=MinWidth, MinHeight=MinHeight,
                         MaxWidth=MaxWidth, MaxHeight=MaxHeight,
                         FixedWidth=FixedWidth, FixedHeight=FixedHeight,
                         InternalHandler = InternalHandler)
        self._label = Label

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return getRadioButtonSize(self._label)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Label': self._label
        }

    def widgetEvent(self, evt):
        ''' an action on underlying widget happened '''
        # our id should be in form of 'RadioButton_radiogroupID_buttonNumber
        # so we split it
        dest = self._id.split('_')
        if len(dest) != 3 or dest[0] != 'RadioGroup':
            return ''
        groupId = dest[1]
        radioItem = int(dest[2])
        group = self._owner.getWidget(groupId)
        return group.widgetEvent(radioItem)

    def dump(self, indent):
        '''
        convert object to string
        '''
        res = super().dump(indent)
        res += f", Label: '{self._label}'"
        return res


class RadioGroup(DialogItem):
    '''
    Radio group
    Groups a sequence of radio buttons
    It has no label not border, if those are required
    you shall insert it into a GroupBox item
    '''
    def __init__(self, *, Id=None, Horz=False, Items=None, Default=0):
        ''' constructor '''
        super().__init__(Id=Id)
        if Items is None:
            Items = []
        self._items = Items
        if Default is None:
            Default = 0
        elif Default >= len(Items):
            Default = len(Items) - 1
        if Default < 0:
            Default = 0
        self._default = Default
        self._current = Default
        if Horz:
            self._sizer = HSizer()
        else:
            self._sizer = VSizer()

        # as Id can be None now, and we dont' have a reference to Dialog object
        # we can't setup the buttons ids, which are composed
        # by box id + '_' + button index.
        # We'll do it later when constructing the UNO dialog
        for item in self._items:
            self._sizer.add(RadioButton(Label=item))
        self._sizer._x,  self._sizer._y = 0,  0
        self._x,  self._y = 0,  0
        self._width,  self._height = 0,  0

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        return self._sizer.calcMinSize()

    def _equalizeElements(self):
        '''
        Equalize all elements sizes in Sizer
        '''
        self._sizer._equalizeElements()

    def _adjustLayout(self):
        '''
        Adjust layout of contained Sizer
        '''
        self._sizer._x = self._x
        self._sizer._y = self._y
        self._sizer._adjustLayout()

    def add(self, *items):
        ''' add elements to group '''
        for item in items:
            self._items.append(item)

    def _addUnoItems(self,  owner):
        '''
        fill UNO dialog with items
        '''
        self._owner = owner

        # fix Id, if it's None
        # we need it to handle buttons
        if self._id is None:
            self._id = owner._getNextId()
        # adjust buttons ids - they must follow
        # the schema "RadioGroup_rgID_buttonIdx
        # so we can handle the events
        curId = 0
        for item in self._sizer._items:
            item._id = 'RadioGroup_' + self._id + '_' + str(curId)
            curId += 1

        # now add the radio buttons
        self._sizer._addUnoItems(owner)

        # select current item
        self.setCurrent(self._current)

    def _destruct(self):
        '''
        removes all reference to owner and UNO widget
        so we know that dialog is not in running state
        '''
        self._sizer._destruct()

    def widgetEvent(self, param):

        # param is the button number, here
        # already extracted by button handler
        """Memorizza l'indice del pulsante radio attivato e ne restituisce il valore."""
        self._current = param

        return param

    def getWidget(self,  wId):
        ''' gets widget by Id '''
        if self._id == wId:
            return self
        return self._sizer.getWidget(wId)

    def __getitem__(self, key):
        """Restituisce il widget corrispondente all'identificatore specificato nel gruppo radio."""
        return self.getWidget(key)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return None

    def getCount(self):
        ''' get number of radio buttons '''
        return len(self._sizer._items)

    def getCurrent(self):
        '''
        gets the currently active radio button index
        starting from 0
        '''
        return self._current

    def setCurrent(self,  current):
        '''
        sets the currently active radio button index
        if dialog is displaying, set also the widget on it
        '''
        self._current = current
        if self._owner is not None:
            idx = 0
            for item in self._sizer._items:
                item._UNOControlModel.State = idx == current
                idx += 1

    def dump(self,  indent):
        '''
        bring a string representation of object
        '''
        res = super().dump(indent) + '\n'
        for item in self._sizer._items:
            res += item.dump(indent + 1) + '\n'
        res += 4 * indent * ' ' + '}'
        return res

    def getData(self):
        """Restituisce l'indice del pulsante radio attualmente selezionato."""
        return self.getCurrent()

    def setData(self, d):
        """Imposta l'indice del pulsante radio selezionato."""
        self.setCurrent(d)


class GroupBox(DialogItem):
    '''
    Group box
    Display a box with optional border and label
    Used mostly to group items
    In behaviour is similar to Dialog
    '''
    def __init__(self, *, Id=None, Label='aLabel', Horz=False, Items=None):
        ''' constructor '''
        super().__init__(Id=Id)
        self._label = Label
        if Horz:
            self._sizer = HSizer(Items=Items)
        else:
            self._sizer = VSizer(Items=Items)
        self._sizer._x,  self._sizer._y = GROUPBOX_LEFT_BORDER,  GROUPBOX_TOP_BORDER
        self._x,  self._y = 0,  0
        self._width,  self._height = 0,  0

    def calcMinSize(self):
        '''
        Calculate widget's minimum size
        '''
        wl,  hl = getTextBox(self._label)
        ws,  hs = self._sizer.calcMinSize()
        return (
                max(wl, ws + GROUPBOX_LEFT_BORDER + GROUPBOX_RIGHT_BORDER),
                max(hl, hs + GROUPBOX_TOP_BORDER + GROUPBOX_BOTTOM_BORDER))

    def _equalizeElements(self):
        '''
        Equalize all elements sizes in Sizer
        '''
        self._sizer._equalizeElements()

    def _adjustLayout(self):
        '''
        Adjust layout of contained Sizer
        '''
        self._sizer._x = self._x + GROUPBOX_LEFT_BORDER
        self._sizer._y = self._y + GROUPBOX_TOP_BORDER
        self._sizer._adjustLayout()

    def add(self, *items):
        ''' add elements to group '''
        for item in items:
            self._sizer._items.append(item)

    def _addUnoItems(self,  owner):
        '''
        fill UNO dialog with items
        '''
        super()._addUnoItems(owner)
        self._sizer._addUnoItems(owner)

    def _destruct(self):
        '''
        removes all reference to owner and UNO widget
        so we know that dialog is not in running state
        '''
        super()._destruct()
        self._sizer._destruct()

    def getWidget(self,  wId):
        ''' gets widget by Id '''
        if self._id == wId:
            return self
        return self._sizer.getWidget(wId)

    def __getitem__(self, key):
        """Restituisce il widget corrispondente all'identificatore specificato nella cornice."""
        return self.getWidget(key)

    def getProps(self):
        '''
        Get control's properties (name+value)
        to be set in UNO
        MUST be redefined on each visible control
        '''
        return {
            'Label': self._label
        }

    def getAction(self):
        '''
        Gets a string representing the action on the control
        This string will be sent to event handler along with control name
        If the value returned is None or an empty string, no action will be performed
        '''
        return None

    def dump(self,  indent):
        '''
        bring a string representation of object
        '''
        res = super().dump(indent) + '\n'
        for item in self._sizer._items:
            res += item.dump(indent + 1) + '\n'
        res += 4 * indent * ' ' + '}'
        return res


class Dialog(unohelper.Base, XJobExecutor,  XTopWindowListener):
    '''
    Main dialog class
    '''
    def __init__(self, *, Title='', Horz=False, Handler=None, CanClose=True, Items=None):
        ''' constructor '''
        unohelper.Base.__init__(self)
        self._title = Title
        if Horz:
            self._sizer = HSizer(Items=Items)
        else:
            self._sizer = VSizer(Items=Items)
        self._sizer._x,  self._sizer._y = DIALOG_BORDERS,  DIALOG_BORDERS
        self._x,  self._y = 0,  0
        self._width,  self._height = 0,  0
        self._handler = Handler
        self._canClose = CanClose
        self._showing = False
        self._retVal = None

        self._nextId = 0

    def _layout(self):
        '''
        Optimize widget's placement inside dialog based on
        constraints, sizers and spacers
        '''
        # first, calculate minimum size for ALL widgets on widget tree
        # and adjust it on constraints
        self._sizer._adjustSize()

        # equalize all container's elements
        self._sizer._equalizeElements()

        self._sizer._adjustLayout()
        self._width = self._sizer._width + 2 * DIALOG_BORDERS
        self._height = self._sizer._height + 2 * DIALOG_BORDERS

    def add(self, *items):
        ''' add elements to dialog '''
        for item in items:
            self._sizer._items.append(item)

    def dump(self):
        '''
        convert object to string
        '''
        res = f'Dialog: {{X:{self._x}, Y:{self._y}'
        res += f' , Width:{self._width}, Height:{self._height}\n'
        res += self._sizer.dump(1) + "\n"
        res += "}"
        return res

    def __repr__(self):
        '''
        convert object to string
        '''
        return self.dump()

    def _getNextId(self):
        ''' gets next free Id '''
        self._nextId += 1
        return str(self._nextId)

    def _construct(self):
        '''
        build internal dialog's UNO structures
        '''
        self._nextId = 0

        # Optimize widget's placement inside dialog based on
        # constraints, sizers and spacers
        self._layout()

        # we try to place the dialog bar at center of parent window
        pW, pH = getParentWindowSize()
        self._x = int((pW - self._width) / 2)
        self._y = int((pH - self._height) / 2)

        # create UNO dialog
        self._localContext = LeenoUtils.getComponentContext()
        self._serviceManager = self._localContext.ServiceManager
        self._toolkit = self._serviceManager.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", self._localContext)

        # create dialog model and set its properties properties
        self._dialogModel = self._serviceManager.createInstance(
            "com.sun.star.awt.UnoControlDialogModel")

        xScale,  yScale = getScaleFactors()
        self._dialogModel.PositionX = int(self._x * xScale)
        self._dialogModel.PositionY = int(self._y * yScale)
        self._dialogModel.Width = int(self._width * xScale)
        self._dialogModel.Height = int(self._height * yScale)

        self._dialogModel.Name = "Default"
        self._dialogModel.Moveable = True
        self._dialogModel.Title = self._title
        self._dialogModel.DesktopAsParent = False

        # setup the Closeable flag to False
        # this makes the dialog impossible to close clicking on X
        # on top bar or pressing escape; this MUST be done in
        # windowClosing handler
        self._dialogModel.Closeable = False

        # create the dialog container and set our dialog model into it
        self._dialogContainer = self._serviceManager.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", self._localContext)

        self._dialogContainer.setModel(self._dialogModel)

        self._showing = False

        # fill UNO dialog with items
        self._sizer._addUnoItems(self)

        # add close listener
        self._dialogContainer.addTopWindowListener(self)

    def _destruct(self):
        '''
        Resets internal pointers to UNO objects
        so we'll be able to know if dialog is running or not
        '''
        self._sizer._destruct()

        # fondamentale per poter recuperare correttamente
        # il parent quando il dialogo viene chiuso...
        self._dialogContainer.dispose()

    def _presetWidgets(self):
        """Esegue l'inizializzazione preliminare dei widget contenuti nel dialogo."""
        self._sizer._presetWidgets()

    def windowClosing(self,  evt):
        '''
        We didn't find a way to stop closing here, so we use the
        Closeable property of DialogModel to disallow closing
        Here we just catch the closing op to set return value
        Even if Closeable is set to False, this hook gets called
        '''
        if self._canClose:
            self._dialogContainer.endDialog(-1)
            self._retVal = -1
            self._showing = False

    def actionPerformed(self, widget, widgetId, param):
        '''
        internal event handler
        will call a provided external event handler
        '''
        # if we've got an handler, we process the command inside it
        # and if returning True we close the dialog
        # if no handler or returning false, we process the event from here
        if self._handler is not None:
            if self._handler(self, widgetId, widget, param):
                return

        if widget is None:
           return

        if hasattr(widget,  '_retVal') and widget._retVal is not None:
            self.stop(widget._retVal)

    def run(self):
        '''
        Runs the dialog and wait for completion
        '''
        # constructs the dialog
        self._construct()

        # execute it
        # signal that we showed the dialog
        self._showing = True

        self._dialogContainer.setVisible(True)
        self._dialogContainer.createPeer(self._toolkit, None)

        # some widgets, in my case ListBox, can't be preset with the dialog
        # still not constructed. So we do a sort of finalization here
        # awful, but no other way found
        self._presetWidgets()

        self._dialogContainer.execute()

        self._showing = False

        self._destruct()

        return self._retVal

    def stop(self,  RetVal=None):
        '''
        Stops the dialog
        Shall be called from inside an handler
        '''
        if RetVal is not None:
            self._retVal = RetVal
        self._showing = False
        self._dialogContainer.endExecute()

    def show(self):
        '''
        Shows the dialog without waiting for completion
        '''
        # constructs the dialog
        self._construct()

        self._showing = True
        self._dialogContainer.setVisible(True)

    def hide(self):
        '''
        Hide the dialog
        '''
        self._dialogContainer.setVisible(False)
        self._showing = False

        self._destruct()

    def getWidget(self,  wId):
        ''' get widget by ID'''
        return self._sizer.getWidget(wId)

    def __getitem__(self, key):
        """Restituisce il widget corrispondente all'identificatore specificato nel dialogo."""
        return self.getWidget(key)

    def showing(self):
        """Indica se il dialogo è in fase di visualizzazione attiva."""
        return self._showing

    def getValue(self):
        """Restituisce il valore di ritorno impostato alla chiusura del dialogo."""
        return self._retVal

    def setData(self, data):
        ''' use a dictionary to fillup dialog data '''
        for key, val in data.items():
            widget = self.getWidget(key)
            if widget is not None:
                widget.setData(val)
            else:
                print(f"Widget with Id='{key}' not found")

    def getData(self, fields):
        '''
        retrieve all data fields with names in 'fields'
        return a dictionary
        '''
        res = {}
        for key in fields:
            widget = self.getWidget(key)
            val = widget.getData()
            res[key] = val
        return res


######################################################################
## SOME COMMON DIALOGS
######################################################################

def FileSelect(titolo='Scegli il file...', est='*.*', mode=0, startPath=None, defaultName=None):
    """
    titolo  { string }  : titolo del FilePicker
    est     { string }  : filtro di visualizzazione file
    mode    { integer } : modalità di gestione del file

    Apri file:  `mode in(0, 6, 7, 8, 9)`
    Salva file: `mode in(1, 2, 3, 4, 5, 10)`
    see:('''http://api.libreoffice.org/docs/idl/ref/
            namespacecom_1_1sun_1_1star_1_1ui_1_1
            dialogs_1_1TemplateDescription.html''' )
    see:('''http://stackoverflow.com/questions/30840736/
        libreoffice-how-to-create-a-file-dialog-via-python-macro''')
    """
    estensioni = {'*.*': 'Tutti i file(*.*)',
                  '*.odt': 'Writer(*.odt)',
                  '*.ods': 'Calc(*.ods)',
                  '*.xls': 'Excel(*.xls)',
                  '*.xlsx': 'Excel(*.xlsx)',
                  '*.odb': 'Base(*.odb)',
                  '*.odg': 'Draw(*.odg)',
                  '*.odp': 'Impress(*.odp)',
                  '*.odf': 'Math(*.odf)',
                  '*.xpwe': 'Primus(*.xpwe)',
                  '*.xml;*.zip': 'XML e ZIP(*.xml;*.zip)',
                  '*.xml': 'XML(*.xml)',
                  '*.zip': 'ZIP(*.zip)',
                  '*.svg': 'SVG(*.svg)',
                  '*.png': 'PNG(*.png)',
                  '*.dcf': 'DCF(*.dcf)',
                  '*.dat': 'dat(*.dat)',
                  '*.md': 'Markdown(*.md)',
                  '*.json': 'JSON(*.json)',
                  '*.json;*.zip': 'JSON e ZIP(*.json;*.zip)',
                  '*.json;*.zip;*.txt': 'JSON, ZIP e TXT(*.json;*.zip;*.txt)'}
    ctx = uno.getComponentContext()
    oFilePicker = ctx.ServiceManager.createInstanceWithContext("com.sun.star.ui.dialogs.FilePicker", ctx)
    oFilePicker.initialize((mode, ))

    # try to get path from current document, if any
    # if not, look into config to fetch last used one
    if startPath is None:
        oPath = getDefaultPath()
    else:
        oPath = startPath
    oPath = os.path.join(oPath, '')
    oPath = uno.systemPathToFileUrl(oPath)
    oFilePicker.setDisplayDirectory(oPath)

    oFilePicker.Title = titolo
    app = estensioni.get(est)
    try:
        oFilePicker.appendFilter(app, est)
        oFilePicker.setCurrentFilter(app)
    except Exception as e:
        NotifyDialog(Title = 'ERRORE!', Text=f"Estensione '{est}' non presente in 'Dialogs.FileSelect': {str(e)}")
        return

    if defaultName:
        oFilePicker.setDefaultName(defaultName)

    if oFilePicker.execute():
        oPath = uno.fileUrlToSystemPath(oFilePicker.getFiles()[0])
        storeLastPath(oPath)
        return oPath
    return None


def FolderSelect(titolo='Scegli la cartella...', startPath=None):
    """
    Apre un dialog per la selezione di una cartella

    Args:
        titolo (str): titolo del FolderPicker
        startPath (str, optional): percorso iniziale. Se None, usa il percorso predefinito

    Returns:
        str: percorso della cartella selezionata con trailing separator, None se annullato
    """
    ctx = uno.getComponentContext()
    oFolderPicker = ctx.ServiceManager.createInstanceWithContext("com.sun.star.ui.dialogs.FolderPicker", ctx)

    # Determina il percorso iniziale
    if startPath is None:
        oPath = getDefaultPath()
    else:
        oPath = startPath

    # Verifica che oPath sia una stringa valida e non vuota
    if not oPath or not isinstance(oPath, str) or oPath.strip() == '':
        oPath = os.path.expanduser("~")

    # Imposta la directory di partenza con fallback
    try:
        oPath = os.path.join(oPath, '')  # Assicura il trailing separator
        oFolderPicker.setDisplayDirectory(uno.systemPathToFileUrl(oPath))
    except Exception:
        try:
            oFolderPicker.setDisplayDirectory(uno.systemPathToFileUrl(os.path.expanduser("~")))
        except Exception:
            # Se anche il fallback fallisce, non interrompiamo: il picker userà la directory di sistema
            pass

    oFolderPicker.Title = titolo

    try:
        if oFolderPicker.execute():
            selected_dir = oFolderPicker.getDirectory()
            oPath = uno.fileUrlToSystemPath(selected_dir)
            oPath = os.path.join(oPath, '')  # Normalizza con trailing separator
            storeLastPath(oPath)
            return oPath
    except Exception:
        # Ignora errori di esecuzione e ritorna None
        pass

    return None



_ICON_TO_MSG_TYPE = {
    'info': INFOBOX,
    'question': QUERYBOX,
    'warning': WARNINGBOX,
    'error': ERRORBOX,
    'success': INFOBOX,
}


def getParentWindow():
    """Finestra contenitrice del documento attivo, per ancorare i dialoghi UNO."""
    try:
        doc = LeenoUtils.getDocument()
        if doc:
            return doc.CurrentController.Frame.ContainerWindow
    except Exception:
        pass
    return None


def messageBox(*, text, title='', msg_type=INFOBOX, buttons=BUTTONS_OK, parent=None):
    """
    Message box nativa LibreOffice (com.sun.star.awt.Toolkit.createMessageBox).
    Restituisce il codice UNO di MessageBoxResults (es. YES=2, NO=3).
    """
    text = LeenoUtils.wrap_text(text) or "In allestimento..."
    ctx = LeenoUtils.getComponentContext()
    toolkit = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.awt.Toolkit", ctx)
    return toolkit.createMessageBox(
        parent if parent is not None else getParentWindow(),
        msg_type,
        buttons,
        title or '',
        text,
    ).execute()


def _mapBasicYesNo(uno_result):
    """Converte YES/NO UNO nella convenzione dei vecchi dialog Basic (1=Sì, 0=No)."""
    if uno_result == YES:
        return 1
    if uno_result == NO:
        return 0
    return uno_result


def _mapBasicYesNoCancel(uno_result):
    """Converte YES/NO/CANCEL UNO nella convenzione dei vecchi dialog Basic."""
    if uno_result == YES:
        return 1
    if uno_result == NO:
        return 0
    if uno_result == CANCEL:
        return 2
    return uno_result


def _iconMsgType(icon_type, default=INFOBOX):
    """Restituisce il tipo di messaggio UNO corrispondente all'icona richiesta."""
    return _ICON_TO_MSG_TYPE.get((icon_type or 'info').lower(), default)


def NotifyDialog(*, IconType="info", Title=None, Text=None, MsgType=None,
                 Image=None, FontName=None, FontWeight=100):
    """
    Mostra una message box informativa nativa LibreOffice.

    IconType: 'info', 'warning', 'error', 'success', 'question'
    MsgType: opzionale, constante com.sun.star.awt.MessageBoxType.*
    Image, FontName, FontWeight: ignorati (solo compatibilità con chiamate legacy)
    """
    msg_type = MsgType if MsgType is not None else _iconMsgType(IconType)
    messageBox(
        text=LeenoUtils.wrap_text(Text) or "In allestimento...",
        title=Title or (IconType or 'info').capitalize(),
        msg_type=msg_type,
        buttons=BUTTONS_OK,
    )


def box_notizia(*, Image, Title, Text):
    """Mostra una finestra di dialogo informativa con titolo e testo."""
    return Info(Title=Title, Text=Text)


def notizia(*, Title='', Text=''):
    """Mostra una finestra di dialogo informativa."""
    return Info(Title=Title, Text=Text)

#######################################################################

def Critical(*, Title='', Text=''):
    """Mostra una finestra di dialogo modale di errore critico."""
    NotifyDialog(Title=Title, Text=Text, MsgType=ERRORBOX)


def Exclamation(*, Title='', Text=''):
    """Mostra una finestra di dialogo modale di avvertimento."""
    NotifyDialog(Title=Title, Text=Text, MsgType=WARNINGBOX)


def Info(*, Title='', Text=''):
    """Mostra una finestra di dialogo modale informativa."""
    NotifyDialog(Title=Title, Text=Text, MsgType=INFOBOX)


def Ok(*, Title='', Text=''):
    """Mostra una finestra di dialogo modale informativa con pulsante di conferma."""
    NotifyDialog(Title=Title, Text=Text, MsgType=INFOBOX)

#######################################################################


def DLG_ask(IconType="info", Image=None, Title=None, Text=None):
    """
    Dialogo Sì/No nativo LibreOffice.
    Restituisce 1 per Sì, 0 per No (convenzione dialog Basic UltimusFree2).
    Image: ignorato (compatibilità legacy).
    """
    msg_type = QUERYBOX if IconType == 'question' else _iconMsgType(IconType, QUERYBOX)
    result = messageBox(
        text=LeenoUtils.wrap_text(Text, width=50) or "In allestimento...",
        title=Title or (IconType or 'info').capitalize(),
        msg_type=msg_type,
        buttons=BUTTONS_YES_NO + DEFAULT_BUTTON_NO,
    )
    return _mapBasicYesNo(result)


def YesNoDialog(IconType="question", Title=None, Text=None, FontName=None):
    """
    Dialogo Sì/No. Restituisce 1 per Sì, 0 per No.
    Nativo LibreOffice; con FontName (es. "Liberation Mono", per testi incolonnati)
    usa un dialogo del modulo, perché la message box nativa non permette di scegliere
    il carattere e manda a capo il testo.
    """
    if not FontName:
        return DLG_ask(IconType=IconType, Title=Title, Text=Text)
    bottom = HSizer()
    bottom.add(Button(Label='Sì', MinWidth=MINBTNWIDTH, RetVal=1))
    bottom.add(Spacer())
    bottom.add(Button(Label='No', MinWidth=MINBTNWIDTH, RetVal=0))
    dlg = Dialog(Title=Title or 'Question',
                 Items=[FixedText(Text=Text or '', FontName=FontName), Spacer(), bottom])
    return 1 if dlg.run() == 1 else 0


def YesNoCancelDialog(IconType="question", Image=None, Title=None, Text=None, Default="no"):
    """
    Dialogo Sì / No / Annulla nativo LibreOffice.
    Restituisce 1 -> Sì, 0 -> No, 2 -> Annulla.
    Image: ignorato (compatibilità legacy).
    Default: "no" (predefinito) o "yes", pulsante preselezionato.
    """
    default = DEFAULT_BUTTON_YES if str(Default).lower() == "yes" else DEFAULT_BUTTON_NO
    result = messageBox(
        text=LeenoUtils.wrap_text(Text, width=50) or "Procedere?",
        title=Title or (IconType or 'question').capitalize(),
        msg_type=QUERYBOX,
        buttons=BUTTONS_YES_NO_CANCEL + default,
    )
    return _mapBasicYesNoCancel(result)


def MultiButton(*, Icon=None, Title='', Text='', Buttons=None):
    """Mostra un dialogo con testo, icona opzionale e pulsanti a scelta multipla."""
    if Buttons is None:
        return None
    top = HSizer()
    if Icon is not None:
        top.add(ImageControl(Image=Icon))
        top.add(Spacer())
    top.add(FixedText(Text=Text))
    bottom = HSizer()
    idx = 0
    for label, value in Buttons.items():
        bottom.add(Button(Label=label, MinWidth=MINBTNWIDTH, RetVal=value))
        if idx < len(Buttons) - 1:
            bottom.add(Spacer())
        idx += 1
    dlg = Dialog(Title=Title, Items=[top, Spacer(), bottom])
    return dlg.run()


def pickDate(curDate=None):
    '''
    Allow to pick a date from a calendar
    '''
    if curDate is None:
        curDate = date.today()

    def rgb(r, g, b):
        """Converte le componenti cromatiche rosso, verde e blu in un intero RGB."""
        return 256*256*r + 256*g + b


    btnWidth, btnHeight = getButtonSize('<<')
    dateWidth, dummy = getTextBox('88 SETTEMBRE 8888XX')

    workdaysBkColor = rgb(224, 224, 224)
    workdaysFgColor = rgb(0, 0, 0)
    holydaysBkColor = rgb(255, 153, 153)
    holydaysFgColor = rgb(0, 0, 0)

    # create daynames list with spacers
    dayNamesLabels = [FixedText(
        Text=LeenoUtils.DAYNAMES[0], Align=1,
        BackgroundColor=rgb(192, 192, 192),
        TextColor=rgb(255, 255, 255),
        FixedWidth=btnWidth, FixedHeight=btnHeight
    )]
    for day in LeenoUtils.DAYNAMES[1:]:
        dayNamesLabels.append(Spacer())
        dayNamesLabels.append(
            FixedText(Text=day, Align=1,
                BackgroundColor=workdaysBkColor if day not in ('Sab', 'Dom') else holydaysBkColor,
                TextColor=workdaysFgColor if day not in ('Sab', 'Dom') else holydaysFgColor,
                FixedWidth=btnWidth, FixedHeight=btnHeight
            )
        )

    def mkDayLabels():
        """Genera le righe di pulsanti del calendario per i giorni del mese."""
        monthDay = 1
        weeks = []
        for week in range(0, 5):
            items = []
            id = str(week) + '.0'
            items.append(Button(
                Id=id, Label=str(monthDay),
                BackgroundColor=workdaysBkColor,
                TextColor=workdaysFgColor,
                FixedWidth=btnWidth, FixedHeight=btnHeight
            ))
            monthDay += 1
            for day in range(1, 7):
                items.append(Spacer())
                id = str(week) + '.' + str(day)
                items.append(Button(
                    Id=id, Label=str(monthDay),
                    BackgroundColor=workdaysBkColor if day not in (5, 6) else holydaysBkColor,
                    TextColor=workdaysFgColor if day not in (5, 6) else holydaysFgColor,
                    FixedWidth=btnWidth, FixedHeight=btnHeight
                ))
                monthDay += 1
            weeks.append(HSizer(Items=items))
            weeks.append(Spacer())
        return weeks

    def loadDate(dlg, dat):
        """Aggiorna i numeri dei giorni e l'etichetta del calendario in base alla data."""
        day = - LeenoUtils.firstWeekDay(dat) + 1
        days = LeenoUtils.daysInMonth(dat)
        for week in range(0, 5):
            for wDay in range(0, 7):
                id = str(week) + '.' + str(wDay)
                if day <= 0 or day > days:
                    dlg[id].setLabel('')
                else:
                    dlg[id].setLabel(str(day))
                day += 1

        dlg['date'].setText(LeenoUtils.date2String(dat))

    def handler(dlg, widgetId, widget, cmdStr):
        """Gestisce gli eventi dei controlli del calendario per il cambio data."""
        nonlocal curDate
        if widgetId == 'prevYear':
            curDate = date(year=curDate.year-1, month=curDate.month, day=curDate.day)
        elif widgetId == 'prevMonth':
            month = curDate.month - 1
            if month < 1:
                month = 12
                year = curDate.year - 1
            else:
                year = curDate.year
            curDate = date(year=year, month=month, day=curDate.day)
        elif widgetId == 'nextMonth':
            month = curDate.month + 1
            if month > 12:
                month = 1
                year = curDate.year + 1
            else:
                year = curDate.year
            curDate = date(year=year, month=month, day=curDate.day)
        elif widgetId == 'nextYear':
            curDate = date(year=curDate.year+1, month=curDate.month, day=curDate.day)
        elif widgetId == 'today':
            curDate = date.today()
        elif '.' in widgetId:
            txt = widget.getLabel()
            if txt == '':
                return
            day = int(txt)
            curDate = date(year=curDate.year, month=curDate.month, day=day)
        else:
            return
        loadDate(dlg, curDate)

    dlg = Dialog(Title='Selezionare la data', Horz=False, CanClose=True, Handler=handler, Items=[
        HSizer(Items=[
            Button(Id='prevYear', Icon='Icons-24x24/leftdbl.png'),
            Spacer(),
            Button(Id='prevMonth', Icon='Icons-24x24/leftsng.png'),
            Spacer(),
            FixedText(Id='date', Text='99 Settembre 9999', Align=1, FixedWidth=dateWidth),
            Spacer(),
            Button(Id='nextMonth', Icon='Icons-24x24/rightsng.png'),
            Spacer(),
            Button(Id='nextYear', Icon='Icons-24x24/rightdbl.png'),
        ]),
        Spacer(),
        HSizer(Items=dayNamesLabels),
        Spacer()
    ] + mkDayLabels() + [
        Spacer(),
        HSizer(Items=[
            Spacer(),
            Button(Label='Ok', MinWidth=MINBTNWIDTH, Icon='Icons-24x24/ok.png',  RetVal=1),
            Spacer(),
            Button(Id='today', Label='Oggi', MinWidth=MINBTNWIDTH),
            Spacer(),
            Button(Label='Annulla', MinWidth=MINBTNWIDTH, Icon='Icons-24x24/cancel.png',  RetVal=-1),
            Spacer()
        ])
    ])

    loadDate(dlg, curDate)
    if dlg.run() < 0:
        return None
    return curDate
